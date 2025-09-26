VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmEMSS501 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   9390
   ClientLeft      =   1500
   ClientTop       =   1560
   ClientWidth     =   11835
   LinkTopic       =   "Form1"
   ScaleHeight     =   9390
   ScaleWidth      =   11835
   ShowInTaskbar   =   0   'False
   Begin VB.Frame fraButtom 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "Frame4"
      Height          =   510
      Left            =   45
      TabIndex        =   46
      Top             =   6660
      Width           =   11670
      Begin VB.CommandButton cmdPrintDetail 
         Caption         =   "พิมพ์รายละเอียด"
         Height          =   375
         Left            =   6840
         TabIndex        =   39
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ยกเลิก"
         Height          =   375
         Left            =   10290
         TabIndex        =   41
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "ออก"
         Height          =   375
         Left            =   10290
         TabIndex        =   42
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdAdd 
         Caption         =   "เพิ่ม"
         Height          =   375
         Left            =   45
         TabIndex        =   34
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdEdit 
         Caption         =   "แก้ไข"
         Height          =   375
         Left            =   1410
         TabIndex        =   35
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "ลบ"
         Height          =   375
         Left            =   2760
         TabIndex        =   36
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdSave 
         Caption         =   "บันทึก"
         Height          =   375
         Left            =   8910
         TabIndex        =   40
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   375
         Left            =   4110
         TabIndex        =   37
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdPrint 
         Caption         =   "พิมพ์"
         Height          =   375
         Left            =   5460
         TabIndex        =   38
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdSend 
         Caption         =   "ส่งส่วนกลาง"
         Height          =   375
         Left            =   8220
         TabIndex        =   94
         Top             =   45
         Width           =   1425
      End
      Begin VB.CommandButton cmdCancelSend 
         Caption         =   "ส่งกลับ"
         Height          =   375
         Left            =   8220
         TabIndex        =   93
         Top             =   45
         Width           =   1335
      End
   End
   Begin VB.Frame Frame6 
      BackColor       =   &H00FFFFFF&
      Height          =   6630
      Left            =   30
      TabIndex        =   43
      Top             =   45
      Width           =   11670
      Begin VB.Frame fraUserDate 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   420
         Left            =   90
         TabIndex        =   47
         Top             =   6165
         Width           =   11310
         Begin EMS.SmartTextBox txtUsrUpdateDate 
            Height          =   315
            Left            =   9645
            TabIndex        =   48
            TabStop         =   0   'False
            Top             =   45
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            BackColor       =   14737632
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
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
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
            Left            =   6675
            TabIndex        =   49
            TabStop         =   0   'False
            Top             =   45
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   14737632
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
         Begin EMS.SmartTextBox txtUsrCreateDate 
            Height          =   315
            Left            =   3885
            TabIndex        =   50
            TabStop         =   0   'False
            Top             =   45
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            BackColor       =   14737632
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
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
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
            Left            =   1050
            TabIndex        =   51
            TabStop         =   0   'False
            Top             =   45
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   14737632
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
         Begin VB.Frame Frame2 
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   0  'None
            Height          =   330
            Left            =   90
            TabIndex        =   52
            Top             =   90
            Width           =   11310
            Begin VB.Label Label8 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่สร้าง "
               ForeColor       =   &H00000000&
               Height          =   330
               Left            =   2640
               TabIndex        =   56
               Top             =   15
               Width           =   1140
            End
            Begin VB.Label Label9 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "ผู้สร้าง  "
               ForeColor       =   &H00000000&
               Height          =   330
               Left            =   -90
               TabIndex        =   55
               Top             =   15
               Width           =   1050
            End
            Begin VB.Label Label10 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "ผู้แก้ไข "
               ForeColor       =   &H00000000&
               Height          =   330
               Left            =   5505
               TabIndex        =   54
               Top             =   15
               Width           =   1050
            End
            Begin VB.Label Label11 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่แก้ไข "
               ForeColor       =   &H00000000&
               Height          =   330
               Left            =   8160
               TabIndex        =   53
               Top             =   15
               Width           =   1365
            End
         End
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   5505
         Left            =   30
         TabIndex        =   45
         Top             =   630
         Width           =   11520
         Begin VB.Frame fraChangeBudget 
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   0  'None
            Height          =   435
            Left            =   3960
            TabIndex        =   88
            Top             =   -60
            Width           =   4485
            Begin EMS.SmartTextBox txtYear 
               Height          =   315
               Left            =   1140
               TabIndex        =   0
               Top             =   60
               Width           =   750
               _ExtentX        =   1323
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
            Begin EMS.SmartTextBox txtSeqeunce 
               Height          =   315
               Left            =   2760
               TabIndex        =   89
               TabStop         =   0   'False
               Top             =   60
               Width           =   690
               _ExtentX        =   1217
               _ExtentY        =   556
               Alignment       =   2
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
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
            Begin VB.Label Label15 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ครั้งที่ "
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   2295
               TabIndex        =   91
               Top             =   105
               Width           =   420
            End
            Begin VB.Label Label16 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ปีงบประมาณ"
               ForeColor       =   &H00FF0000&
               Height          =   195
               Left            =   225
               TabIndex        =   90
               Top             =   105
               Width           =   870
            End
         End
         Begin VB.Frame FrameTab 
            BackColor       =   &H00E8EFE0&
            BorderStyle     =   0  'None
            Height          =   3555
            Index           =   1
            Left            =   30
            TabIndex        =   80
            Top             =   30
            Width           =   9255
            Begin VB.Frame Frame7 
               BackColor       =   &H00E8EFE0&
               Caption         =   "ผู้รับรอง"
               Height          =   2055
               Left            =   6360
               TabIndex        =   84
               Top             =   1200
               Width           =   3015
               Begin VB.CommandButton cmdDate 
                  Height          =   300
                  Index           =   1
                  Left            =   2280
                  Style           =   1  'Graphical
                  TabIndex        =   33
                  TabStop         =   0   'False
                  Top             =   1320
                  Width           =   300
               End
               Begin EMS.SmartTextBox txtPS_Pos 
                  Height          =   315
                  Left            =   960
                  TabIndex        =   31
                  Top             =   840
                  Width           =   1695
                  _ExtentX        =   2990
                  _ExtentY        =   556
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableBackColor=   14936298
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
               Begin MSMask.MaskEdBox mskDate 
                  Height          =   300
                  Index           =   1
                  Left            =   960
                  TabIndex        =   32
                  Top             =   1320
                  Width           =   1275
                  _ExtentX        =   2249
                  _ExtentY        =   529
                  _Version        =   393216
                  Appearance      =   0
                  MaxLength       =   10
                  Mask            =   "##/##/####"
                  PromptChar      =   "_"
               End
               Begin EMS.ComboSelect cboPS_Name 
                  Height          =   315
                  Left            =   270
                  TabIndex        =   30
                  Top             =   390
                  Width           =   2415
                  _ExtentX        =   4260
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
               Begin VB.Label lblPS_Date 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "วันที่"
                  Height          =   195
                  Left            =   540
                  TabIndex        =   86
                  Top             =   1320
                  Width           =   315
               End
               Begin VB.Label lblPS_Pos 
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "ตำแหน่ง"
                  Height          =   195
                  Left            =   240
                  TabIndex        =   85
                  Top             =   840
                  Width           =   600
               End
            End
            Begin VB.Frame Frame8 
               BackColor       =   &H00E8EFE0&
               Caption         =   "ผู้ทำรายงาน"
               Height          =   2055
               Left            =   2400
               TabIndex        =   81
               Top             =   1200
               Width           =   3015
               Begin VB.CommandButton cmdDate 
                  Height          =   300
                  Index           =   0
                  Left            =   2280
                  Style           =   1  'Graphical
                  TabIndex        =   29
                  TabStop         =   0   'False
                  Top             =   1320
                  Width           =   300
               End
               Begin EMS.SmartTextBox txtReport_Pos 
                  Height          =   315
                  Left            =   960
                  TabIndex        =   27
                  Top             =   840
                  Width           =   1695
                  _ExtentX        =   2990
                  _ExtentY        =   556
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableBackColor=   14936298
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
               Begin MSMask.MaskEdBox mskDate 
                  Height          =   300
                  Index           =   0
                  Left            =   960
                  TabIndex        =   28
                  Top             =   1320
                  Width           =   1275
                  _ExtentX        =   2249
                  _ExtentY        =   529
                  _Version        =   393216
                  Appearance      =   0
                  MaxLength       =   10
                  Mask            =   "##/##/####"
                  PromptChar      =   "_"
               End
               Begin EMS.ComboSelect cboReport_Name 
                  Height          =   315
                  Left            =   270
                  TabIndex        =   26
                  Top             =   390
                  Width           =   2415
                  _ExtentX        =   4260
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
               Begin VB.Label lblReport_Pos 
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "ตำแหน่ง"
                  Height          =   195
                  Left            =   240
                  TabIndex        =   83
                  Top             =   840
                  Width           =   600
               End
               Begin VB.Label lblReport_Date 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "วันที่"
                  Height          =   195
                  Left            =   540
                  TabIndex        =   82
                  Top             =   1320
                  Width           =   315
               End
            End
         End
         Begin EMS_Control.SmartTab stbMainMenu 
            Height          =   435
            Left            =   30
            TabIndex        =   60
            Top             =   90
            Width           =   5505
            _ExtentX        =   9710
            _ExtentY        =   767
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
         Begin VB.Frame FrameTab 
            BackColor       =   &H00E8EFE0&
            Height          =   5025
            Index           =   0
            Left            =   60
            TabIndex        =   61
            Top             =   450
            Width           =   11415
            Begin VB.Frame Frame5 
               BackColor       =   &H00E8EFE0&
               Height          =   1860
               Left            =   0
               TabIndex        =   64
               Top             =   3090
               Width           =   11385
               Begin VB.Frame fraCheck 
                  BackColor       =   &H00E8EFE0&
                  Height          =   465
                  Left            =   1185
                  TabIndex        =   66
                  Top             =   525
                  Width           =   6420
                  Begin VB.CheckBox Check9 
                     BackColor       =   &H00E8EFE0&
                     Caption         =   "9"
                     Height          =   240
                     Left            =   5925
                     TabIndex        =   16
                     TabStop         =   0   'False
                     Top             =   180
                     Width           =   390
                  End
                  Begin VB.CheckBox Check8 
                     BackColor       =   &H00E8EFE0&
                     Caption         =   "8"
                     Height          =   240
                     Left            =   5400
                     TabIndex        =   15
                     TabStop         =   0   'False
                     Top             =   180
                     Width           =   510
                  End
                  Begin VB.CheckBox Check7 
                     BackColor       =   &H00E8EFE0&
                     Caption         =   "7"
                     Height          =   240
                     Left            =   4905
                     TabIndex        =   14
                     TabStop         =   0   'False
                     Top             =   180
                     Width           =   510
                  End
                  Begin VB.CheckBox Check2 
                     BackColor       =   &H00E8EFE0&
                     Caption         =   "2"
                     Height          =   240
                     Left            =   2325
                     TabIndex        =   9
                     TabStop         =   0   'False
                     Top             =   180
                     Width           =   510
                  End
                  Begin VB.CheckBox Check3 
                     BackColor       =   &H00E8EFE0&
                     Caption         =   "3"
                     Height          =   240
                     Left            =   2850
                     TabIndex        =   10
                     TabStop         =   0   'False
                     Top             =   180
                     Width           =   510
                  End
                  Begin VB.CheckBox Check4 
                     BackColor       =   &H00E8EFE0&
                     Caption         =   "4"
                     Height          =   240
                     Left            =   3360
                     TabIndex        =   11
                     TabStop         =   0   'False
                     Top             =   180
                     Width           =   510
                  End
                  Begin VB.CheckBox Check5 
                     BackColor       =   &H00E8EFE0&
                     Caption         =   "5"
                     Height          =   240
                     Left            =   3855
                     TabIndex        =   12
                     TabStop         =   0   'False
                     Top             =   180
                     Width           =   510
                  End
                  Begin VB.CheckBox Check6 
                     BackColor       =   &H00E8EFE0&
                     Caption         =   "6"
                     Height          =   240
                     Left            =   4380
                     TabIndex        =   13
                     TabStop         =   0   'False
                     Top             =   180
                     Width           =   510
                  End
                  Begin VB.CheckBox Check1 
                     BackColor       =   &H00E8EFE0&
                     Caption         =   "1"
                     Height          =   240
                     Left            =   1785
                     TabIndex        =   8
                     TabStop         =   0   'False
                     Top             =   180
                     Width           =   510
                  End
                  Begin VB.CheckBox Check12 
                     BackColor       =   &H00E8EFE0&
                     Caption         =   "12"
                     Height          =   240
                     Left            =   1200
                     TabIndex        =   7
                     TabStop         =   0   'False
                     Top             =   180
                     Width           =   510
                  End
                  Begin VB.CheckBox Check11 
                     BackColor       =   &H00E8EFE0&
                     Caption         =   "11"
                     Height          =   240
                     Left            =   660
                     TabIndex        =   5
                     TabStop         =   0   'False
                     Top             =   180
                     Width           =   510
                  End
                  Begin VB.CheckBox Check10 
                     BackColor       =   &H00E8EFE0&
                     Caption         =   "10"
                     Height          =   240
                     Left            =   105
                     TabIndex        =   6
                     TabStop         =   0   'False
                     Top             =   180
                     Width           =   510
                  End
               End
               Begin VB.CommandButton cmdFind 
                  Caption         =   "..."
                  Height          =   345
                  Left            =   4755
                  TabIndex        =   4
                  TabStop         =   0   'False
                  Top             =   195
                  Width           =   375
               End
               Begin EMS.SmartTextBox txtPriority 
                  Height          =   315
                  Left            =   1200
                  TabIndex        =   2
                  Top             =   210
                  Width           =   675
                  _ExtentX        =   1191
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
               Begin MSMask.MaskEdBox MskMachine 
                  Height          =   330
                  Left            =   3510
                  TabIndex        =   3
                  Top             =   195
                  Width           =   1215
                  _ExtentX        =   2143
                  _ExtentY        =   582
                  _Version        =   393216
                  Appearance      =   0
                  MaxLength       =   12
                  Mask            =   "##-####-##-#"
                  PromptChar      =   "_"
               End
               Begin EMS.SmartTextBox txtMachineDesc 
                  Height          =   315
                  Left            =   5160
                  TabIndex        =   65
                  Top             =   195
                  Width           =   3180
                  _ExtentX        =   5609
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
               Begin EMS.SmartTextBox txtEffort 
                  Height          =   315
                  Left            =   1185
                  TabIndex        =   18
                  Top             =   1050
                  Width           =   1245
                  _ExtentX        =   2196
                  _ExtentY        =   556
                  Alignment       =   1
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   0
                  InputStyle      =   6
                  MaxValue        =   9999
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
               Begin EMS.SmartTextBox txtEst_Repair_Expense 
                  Height          =   315
                  Left            =   4365
                  TabIndex        =   19
                  Top             =   1050
                  Width           =   1680
                  _ExtentX        =   2963
                  _ExtentY        =   556
                  Alignment       =   1
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   0
                  InputStyle      =   2
                  MaxValue        =   999999999999.99
                  MaxLength       =   18
                  ScrollBars      =   0
                  TabOnEnter      =   0   'False
                  Text            =   ""
                  Id              =   ""
                  FixLength       =   0
                  BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                     Name            =   "MS Sans Serif"
                     Size            =   8.25
                     Charset         =   222
                     Weight          =   400
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
               End
               Begin EMS.SmartTextBox txtEst_Part_Expense 
                  Height          =   315
                  Left            =   7800
                  TabIndex        =   20
                  Top             =   1050
                  Width           =   1680
                  _ExtentX        =   2963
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
               Begin EMS.SmartTextBox txtReMark_Req 
                  Height          =   315
                  Left            =   1185
                  TabIndex        =   21
                  Top             =   1410
                  Width           =   8745
                  _ExtentX        =   15425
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
               Begin EMS.SmartTextBox txtMeter 
                  Height          =   315
                  Left            =   8640
                  TabIndex        =   17
                  Top             =   660
                  Width           =   1305
                  _ExtentX        =   2302
                  _ExtentY        =   556
                  Alignment       =   1
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableForeColor=   0
                  InputStyle      =   7
                  MaxValue        =   999999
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
                  Height          =   315
                  Left            =   10080
                  TabIndex        =   25
                  Top             =   1410
                  Width           =   1215
               End
               Begin VB.CommandButton cmdEditDetail 
                  Caption         =   "แก้ไขรายการ"
                  Height          =   315
                  Left            =   10080
                  TabIndex        =   24
                  Top             =   1040
                  Width           =   1215
               End
               Begin VB.CommandButton cmdAddDetail 
                  Caption         =   "เพิ่มรายการ"
                  Height          =   315
                  Left            =   10080
                  TabIndex        =   23
                  Top             =   660
                  Width           =   1215
               End
               Begin VB.Label Label17 
                  AutoSize        =   -1  'True
                  BackColor       =   &H00E8EFE0&
                  Caption         =   "วงเงิน"
                  Height          =   195
                  Left            =   8430
                  TabIndex        =   92
                  Top             =   150
                  Width           =   435
               End
               Begin VB.Label lblPriority 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ความสำคัญ"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   360
                  TabIndex        =   78
                  Top             =   270
                  Width           =   780
               End
               Begin VB.Label lbl1 
                  Alignment       =   1  'Right Justify
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "หมายเลขเครื่องจักรกล"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   1890
                  TabIndex        =   77
                  Top             =   255
                  Width           =   1575
               End
               Begin VB.Label Label5 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "เวลาทำการ"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   345
                  TabIndex        =   76
                  Top             =   1095
                  Width           =   780
               End
               Begin VB.Label Label6 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "ค่าจ้างซ่อม"
                  ForeColor       =   &H00FF0000&
                  Height          =   285
                  Left            =   3330
                  TabIndex        =   75
                  Top             =   1095
                  Width           =   930
               End
               Begin VB.Label Label7 
                  BackStyle       =   0  'Transparent
                  Caption         =   "บาท"
                  ForeColor       =   &H00000000&
                  Height          =   285
                  Left            =   6165
                  TabIndex        =   74
                  Top             =   1095
                  Width           =   465
               End
               Begin VB.Label Label12 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "ค่าอะไหล่"
                  ForeColor       =   &H00FF0000&
                  Height          =   285
                  Left            =   6945
                  TabIndex        =   73
                  Top             =   1095
                  Width           =   735
               End
               Begin VB.Label Label13 
                  BackStyle       =   0  'Transparent
                  Caption         =   "บาท"
                  ForeColor       =   &H00000000&
                  Height          =   330
                  Left            =   9615
                  TabIndex        =   72
                  Top             =   1095
                  Width           =   315
               End
               Begin VB.Label Label14 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "เหตุผลเพิ่มเติม"
                  ForeColor       =   &H00000000&
                  Height          =   195
                  Left            =   60
                  TabIndex        =   71
                  Top             =   1455
                  Width           =   1065
               End
               Begin VB.Label Label2 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "ระบุเดือนที่ซ่อม"
                  ForeColor       =   &H00FF0000&
                  Height          =   195
                  Left            =   60
                  TabIndex        =   70
                  Top             =   690
                  Width           =   1065
               End
               Begin VB.Label Label1 
                  BackStyle       =   0  'Transparent
                  Caption         =   "คน-วัน"
                  ForeColor       =   &H00000000&
                  Height          =   285
                  Left            =   2535
                  TabIndex        =   69
                  Top             =   1095
                  Width           =   585
               End
               Begin VB.Label lblAmount 
                  BackStyle       =   0  'Transparent
                  Caption         =   "ซ่อมปรับปรุงสภาพ : 0.00 บาท"
                  ForeColor       =   &H00000000&
                  Height          =   210
                  Left            =   8430
                  TabIndex        =   68
                  Top             =   360
                  Width           =   2835
               End
               Begin VB.Label Label4 
                  Alignment       =   1  'Right Justify
                  BackStyle       =   0  'Transparent
                  Caption         =   "มิเตอร์ "
                  ForeColor       =   &H00FF0000&
                  Height          =   285
                  Left            =   8040
                  TabIndex        =   67
                  Top             =   690
                  Width           =   555
               End
            End
            Begin VB.Frame Frame4 
               BackColor       =   &H00E8EFE0&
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
               Height          =   3480
               Left            =   9765
               TabIndex        =   62
               Top             =   -360
               Width           =   1605
               Begin VB.CommandButton cmdRepair 
                  Caption         =   "ระบุระบบที่ซ่อม"
                  Height          =   375
                  Left            =   30
                  TabIndex        =   22
                  Top             =   3060
                  Width           =   1335
               End
               Begin GridEX20.GridEX grdEX_Plan_D 
                  Height          =   2580
                  Left            =   30
                  TabIndex        =   63
                  Top             =   465
                  Width           =   1575
                  _ExtentX        =   2778
                  _ExtentY        =   4551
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
                  FormatStyle(1)  =   "frmEMSS501.frx":0000
                  FormatStyle(2)  =   "frmEMSS501.frx":015C
                  FormatStyle(3)  =   "frmEMSS501.frx":020C
                  FormatStyle(4)  =   "frmEMSS501.frx":02C0
                  FormatStyle(5)  =   "frmEMSS501.frx":0398
                  FormatStyle(6)  =   "frmEMSS501.frx":0450
                  ImageCount      =   0
                  PrinterProperties=   "frmEMSS501.frx":0530
               End
            End
            Begin GridEX20.GridEX grdEX_Plan 
               Height          =   2580
               Left            =   15
               TabIndex        =   1
               Top             =   105
               Width           =   9690
               _ExtentX        =   17092
               _ExtentY        =   4551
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
               FormatStyle(1)  =   "frmEMSS501.frx":0708
               FormatStyle(2)  =   "frmEMSS501.frx":0864
               FormatStyle(3)  =   "frmEMSS501.frx":0914
               FormatStyle(4)  =   "frmEMSS501.frx":09C8
               FormatStyle(5)  =   "frmEMSS501.frx":0AA0
               FormatStyle(6)  =   "frmEMSS501.frx":0B58
               ImageCount      =   0
               PrinterProperties=   "frmEMSS501.frx":0C38
            End
            Begin EMS.SmartTextBox txtTotal 
               Height          =   315
               Left            =   8400
               TabIndex        =   87
               Top             =   2730
               Width           =   1305
               _ExtentX        =   2302
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               MaxValue        =   0
               MaxLength       =   17
               ScrollBars      =   0
               TabOnEnter      =   0   'False
               Text            =   ""
               Id              =   ""
               FixLength       =   0
               BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   222
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
            End
            Begin VB.Label Label3 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "รวมประมาณราคาซ่อมทั้งหมด"
               ForeColor       =   &H00000000&
               Height          =   330
               Left            =   6270
               TabIndex        =   79
               Top             =   2760
               Width           =   2040
            End
         End
         Begin VB.Shape Shape1 
            BorderStyle     =   0  'Transparent
            Height          =   5505
            Left            =   0
            Top             =   0
            Width           =   11520
         End
      End
      Begin VB.Frame fraTop 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "Frame5"
         Height          =   495
         Left            =   45
         TabIndex        =   44
         Top             =   135
         Width           =   11535
         Begin VB.Label lblYear 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "2546"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   222
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000C0&
            Height          =   375
            Left            =   2130
            TabIndex        =   59
            Top             =   60
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label lblDailyYear 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ประจำปีงบประมาณ"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   222
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000C0&
            Height          =   375
            Left            =   75
            TabIndex        =   58
            Top             =   45
            Visible         =   0   'False
            Width           =   2265
         End
         Begin VB.Label lblOrg_Code 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "330 : สำนักทางหลวงที่13 (ประจวบคีรีขันธ์)"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   222
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   5175
            TabIndex        =   57
            Top             =   45
            Width           =   6285
         End
      End
   End
End
Attribute VB_Name = "frmEMSS501"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mScreenNo As String
Private Const MODULE_NAME = "frmEMSS501"
Private Const MODULE_NAME2 = "frmEMSS502"
Private mLock As New clsLockUI
Private Const TITLE_NAME = "จัดทำแผนขอซ่อมปรับปรุงสภาพประจำปี"
Private Const TITLE_NAME2 = "เพิ่มเครื่องจักรกลระหว่างปี"
Private Const MENU_NAME_0 = "รายละเอียดจัดทำแผนขอซ่อม"
Private Const MENU_NAME_1 = "ข้อมูลการลงนาม"

Private RepairBudgetAmount As Double

'######################## grid  แผนการซ่อม #################################
Private Const CONST_COL_COUNT = 56
Private Const CONST_FLAG_YEARLY_NAME = 0             '[n] Flag ประจำปีY: ประจำปีN: ระหว่างปี
Private Const CONST_STATUS_NAME = 1                  '[n]   สถานะการอนุมัติW: รออนุมัติA: อนุมัติD: ไม่อนุมัติX: ยกเลิกอนุมัติ
Private Const CONST_EQ_ORDER = 2                     '[n] ความสำคัญในการซ่อมปรับปรุงสภาพ
Private Const CONST_DOH_NO = 3                       '[n]   หมายเลขเครื่องจักรกล
Private Const CONST_DOH_NAME = 4                     '[n] ชื่อเครื่องจักรกล
Private Const CONST_EQ_MAKE_NAME_MODEL_NAME = 5       '[n]   ยี่ห้อ / '[n]  รุ่น
Private Const CONST_OWNER_ORG_CODE_SCODE = 6         '[n] สังกัดหน่วยงาน
Private Const CONST_METER = 7                        '[n] มิเตอร์
Private Const CONST_EXCEED_NAME = 8                  '[n]   เกิน อายุที่ VB ถ้า EXCEED[i] > 0 ให้แสดง เกิน
Private Const CONST_MONTH10 = 9                      '[n]  เดือนที่คาดว่าจะซ่อม เดือน 10Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_MONTH11 = 10                      '[n]  เดือนที่คาดว่าจะซ่อม เดือน 11Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_MONTH12 = 11                      '[n]  เดือนที่คาดว่าจะซ่อม เดือน 12Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_MONTH1 = 12                       '[n]   เดือนที่คาดว่าจะซ่อม เดือน 1Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_MONTH2 = 13                       '[n]   เดือนที่คาดว่าจะซ่อม เดือน 2Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_MONTH3 = 14                       '[n]   เดือนที่คาดว่าจะซ่อม เดือน 3Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_MONTH4 = 15                       '[n]   เดือนที่คาดว่าจะซ่อม เดือน 4Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_MONTH5 = 16                       '[n]   เดือนที่คาดว่าจะซ่อม เดือน 5Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_MONTH6 = 17                       '[n]   เดือนที่คาดว่าจะซ่อม เดือน 6Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_MONTH7 = 18                       '[n]   เดือนที่คาดว่าจะซ่อม เดือน 7Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_MONTH8 = 19                       '[n]   เดือนที่คาดว่าจะซ่อม เดือน 8Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_MONTH9 = 20                       '[n]   เดือนที่คาดว่าจะซ่อม เดือน 9Y = ซ่อม / N = ไม่ซ่อม
Private Const CONST_TOTAL = 21                        'ประมาณค่าจ่างซ่อม + ประมาณค่าอะไหล่
Private Const CONST_EFFORT = 22                       '[n]   เวลาทำการ (คน / วัน)
Private Const CONST_EST_REPAIR_EXPENSE = 23           '[n]   ประมาณค่าจ่างซ่อม
Private Const CONST_EST_PART_EXPENSE = 24             '[n]  ประมาณค่าอะไหล่
Private Const CONST_REMARK_REQ = 25                   '[n]  เหตุผลเพิ่มเติม
Private Const CONST_DOH_ID = 26                       '[n]   ID ของ เครื่องจักรกล
Private Const CONST_MAJOR_ID = 27                     '[n]   ID ของ MAJOR_ID
Private Const CONST_FLAG_YEARLY = 28                  '[n] Flag ประจำปีY: ประจำปีN: ระหว่างปี
Private Const CONST_OWNER_ORG_ID = 29                 '[n] ID ของ หน่วยงานที่เครื่องจักรกลสังกัด
Private Const CONST_EXCEED = 30                       '[n]   เกิน อายุที่ VB ถ้า EXCEED[i] > 0 ให้แสดง เกิน
Private Const CONST_STATUS = 31                       '[n]   สถานะการอนุมัติW: รออนุมัติA: อนุมัติD: ไม่อนุมัติX: ยกเลิกอนุมัติ
Private Const CONST_REQ_CREATE_USER = 32              '[n]   รหัสผู้ใช้ ที่ทำแผนซ่อมปรับปรุงสภาพ
Private Const CONST_REQ_CREATE_DATETIME = 33          '[n]  วันเวลา ที่ทำแผนซ่อมปรับปรุงสภาพ
Private Const CONST_REQ_UPDATE_USER = 34              '[n]   รหัสผู้ใช้ ที่เปลี่ยนแผนซ่อมฯ
Private Const CONST_REQ_UPDATE_DATETIME = 35          '[n]  วันเวลา ที่เปลี่ยนแผนซ่อมปรับปรุงสภาพ
Private Const CONST_APPROVE_DATE = 36                 '[n]   วันที่อนุมัติ/ไม่อนุมัติ
Private Const CONST_FLAG_OWNER_REPAIR = 37            '[n] Flag ให้หน่วยงานซ่อมY = ซ่อมเองN = หน่วยงานอื่นซ่อม
Private Const CONST_ORG_ID_REPAIR = 38                '[n]  Id ของหน่วยงานที่ให้ซ่อม
Private Const CONST_ORG_CODE_SCODE_REPAIR = 39        '[n]   รหัส ของหน่วยงานที่ให้ซ่อม
Private Const CONST_BUDGET_REPAIR = 40                '[n]  งบประมาณค่าจ้างซ่อม
Private Const CONST_BUDGET_PART = 41                  '[n] งบประมาณค่าอะไหล่
Private Const CONST_APP_CREATE_USER = 42              '[n]   รหัสผู้ใช้ ที่อนุมัติเครื่องจักรกลให้ซ่อมปรับปรุงสภาพ
Private Const CONST_APP_CREATE_DATETIME = 43          '[n]  วันเวลา ที่อนุมัติเครื่องจักรกลให้ซ่อมปรับปรุงสภาพ
Private Const CONST_AMOUNT = 44  'วงเงินการซ่อมปรับปรุงสภาพ
Private Const CONST_EQ_YY = 45  'ปีที่เริ่มใช้
Private Const CONST_ECO_LIFE_DOH = 46   'อายุการใช้งานเครื่องจักรกล
Private Const CONST_PLAN_MAJOR_ID = 47
Private Const CONST_PERIOD = 48
Private Const CONST_BUDGET_YEAR = 49
Private Const CONST_REPORT_NAME = 50
Private Const CONST_REPORT_POS = 51
Private Const CONST_REPORT_DATE = 52
Private Const CONST_PS_NAME = 53
Private Const CONST_PS_POS = 54
Private Const CONST_PS_DATE = 55

Private mCArray_Plan As CGrdArray
Private mCArray_Plan_REPORT As CGrdArray
Private mCGridEx_Plan As CGridEX
Private SignName As String
Private SignPos As String
Private signDate As String
Private PSName As String
Private PSPos As String
Private PSDate As String
'######################## grid  ซ่อม #################################
Private Const CONST_COL_COUNT_D = 4
Private Const CONST_EQ_SYSTEM_CODE_D = 0 '[n] รหัสระบบ
Private Const CONST_REPAIR_D = 1 ' ซ่อม
Private Const CONST_EQ_SYSTEM_ID_D = 2 '[n]   ID ของ ระบบที่ซ่อม
Private Const CONST_MAJOR_ID_D = 3 '[n] ID ของ MAJOR_ID

Private mCArray_Plan_D As CGrdArray
Private mCGridEx_Plan_D As CGridEX
Private mClsPlan_D As clsPlan

Private mCArray_Plan_D_REPORT As CGrdArray
Private mClsPlan_D_REPORT As clsPlan
Private mDocSTATUS As String
Private lMax_Peraid As String
Private lYear As String
'######################## grid  ซ่อมที่ #################################
Private Const CONST_COL_COUNT_REPAIR = 6
Private Const CONST_SELECT_REPAIR = 0
Private Const CONST_EQ_SYSTEM_CODE_REPAIR = 1 '[n] รหัสระบบ
Private Const CONST_EQ_SYSTEM_NAME_REPAIR = 2  '[n] ชื่อระบบ
Private Const CONST_EQUIP_IND_ID_REPAIR = 3    '[n]   ดัชนีสภาพ
Private Const CONST_EQ_SYSTEM_ID_REPAIR = 4  '[n]   ID ของ SYSTEM
Private Const CONST_FLAG_REPAIR_REPAIR = 5    '[n] Y: REPAIRN: NO REPAIR


Dim bModeDaliy As Boolean   ' แผนประจำปี

Private Type TypeMode
   Mode As Enum_ScrMode
End Type

Private mScreenMasterMode As TypeMode
Private mScreenDetailMode As TypeMode

Private DohID As String
Private FlagInsertBetweenYear As Boolean

Public Property Let SetMode(bVal As Boolean)
   bModeDaliy = bVal
End Property

Private Sub cmdAddDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

 mScreenDetailMode.Mode = Add
 Call ClearData_Detail
 Call Case_AddData(True)
 Call Lock_ForEdit(True, False, True, True, True, True)
 'cmdSave.Enabled = False
 'cmdCancel.Enabled = False
 mLock.UnlockUI
 If bModeDaliy Then ' ประจำปี
    If txtPriority.Enabled Then txtPriority.SetFocus
 Else
    If MskMachine.Enabled Then MskMachine.SetFocus
 End If
grdEX_Plan.Enabled = False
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
   err.Raise gErrhandler.LastErrNo, "Case_AddData", gErrhandler.LastErrMsg
End Sub


Private Sub cmdCancelSend_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim sOrgId As String
   Dim sOrgCenter As String
   If MsgBox("ต้องการส่งกลับหรือไม่", vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   
   
   Dim errcode As Long
   Dim mFlagYearly  As String
   
   If bModeDaliy Then  ' ประจำปี
      mFlagYearly = "Y"
   Else
      mFlagYearly = "A"
   End If
   
   
   If Not ApprPlanRepair("C") Then GoTo BEFORE_EXIT
   
   Call SplitOrg_Tag(sOrgId, sOrgCenter)
   If Not LoadData_Plan(errcode, mFlagYearly, Trim$(txtYear.Text), sOrgId) Then GoTo BEFORE_EXIT
   
   Call Chk_Enable_Master(errcode)
   If grdEX_Plan.ItemCount > 0 Then grdEX_Plan.row = 1
   Call FillData
   Call chkStatus
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelSend_Click")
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
Dim sBugetYear As String
   If bModeDaliy Then
      If Not GetSetPeriod(sBugetYear, "2", True) Then GoTo BEFORE_EXIT
   End If
   If FlagInsertBetweenYear Then
      If MsgBox(GetMsg(Delete_Data_Confirm, TITLE_NAME2), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   Else
      If MsgBox(GetMsg(Delete_Data_Confirm, TITLE_NAME), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   End If
   If Not Delete_ToDB Then GoTo BEFORE_EXIT
   mScreenMasterMode.Mode = Initial
   mScreenDetailMode.Mode = Initial
   Call bSetUI(mScreenMasterMode.Mode)
   lblYear.Caption = ""
   lblYear.tag = ""
   lblAmount.Caption = "ซ่อมปรับปรุงสภาพ : 0.00 บาท"
   mCArray_Plan_REPORT.Clear
   mCArray_Plan_D_REPORT.Clear
   mCArray_Plan.Clear
   mCArray_Plan_D.Clear
   mCGridEx_Plan.Rebind
   mCGridEx_Plan_D.Rebind
   If Not mClsPlan_D Is Nothing Then Set mClsPlan_D = Nothing
   Set mClsPlan_D = New clsPlan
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

Private Function Delete_ToDB() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String, sThaiData As String
Dim in_PLAN_MAJOR_ID As String, in_ORG_ID As String
Dim in_ORG_CENTER As String
Dim mServiceName As String
Delete_ToDB = False
Call SplitOrg_Tag(in_ORG_ID, in_ORG_CENTER)
in_ORG_CENTER = gUser.Org_Center
in_PLAN_MAJOR_ID = Trim$(lblYear.tag)
pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "PLAN_MAJOR_ID", in_PLAN_MAJOR_ID) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_ID", in_ORG_ID) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_CENTER", in_ORG_CENTER) Then GoTo BEFORE_EXIT
If FlagInsertBetweenYear Then
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", "2") Then GoTo BEFORE_EXIT
Else
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", "1") Then GoTo BEFORE_EXIT
End If
If Not modUtil.CallService(gSASc, "E5_DelPlanRepair", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
If Not SASDShow_Return_Delete(gSASc, rcode) Then GoTo BEFORE_EXIT
Delete_ToDB = True
BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Delete_ToDB")
   err.Raise gErrhandler.LastErrNo, "Delete_ToDB", gErrhandler.LastErrMsg
End Function


Private Sub cmdDeleteDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Dim iRow As Long
Dim sMajor_ID As String

sMajor_ID = Trim$(mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_MAJOR_ID))

'************** Mode add **********
If mScreenDetailMode.Mode = Add Then
   Call Case_AddData(False)
   Call ClearData_Detail
   Call FillData
   mScreenDetailMode.Mode = Initial
   cmdSave.Enabled = True
   cmdCancel.Enabled = True
   mLock.UnlockUI
   If bModeDaliy Then ' ประจำปี
      If txtPriority.Enabled Then txtPriority.SetFocus
   Else
      If MskMachine.Enabled Then MskMachine.SetFocus
   End If
   grdEX_Plan.Enabled = True
   GoTo BEFORE_EXIT
End If

'************** Mode Delete **********
If grdEX_Plan.row > 0 Then
   If mCArray_Plan.ItemCount > 0 Then
      iRow = grdEX_Plan.row
      If MsgBox(GetMsg(Delete_Data_Confirm, "เครื่องจักรกล"), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
         mCArray_Plan.Remove grdEX_Plan.RowIndex(grdEX_Plan.row)
         mCGridEx_Plan.Rebind
         Call Delete_Plan_D(sMajor_ID)
         mCArray_Plan_D.Clear
         mCGridEx_Plan_D.Rebind
         If grdEX_Plan.ItemCount <> 0 Then
           grdEX_Plan.row = iRow
         End If
         Call FillData
   End If
End If


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDeleteDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Delete_Plan_D(ByVal sMajor_ID As String)
On Error GoTo ErrHandle
   
   Call mClsPlan_D.RemoveData(sMajor_ID)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Delete_Plan_D")
   err.Raise gErrhandler.LastErrNo, "Delete_Plan_D", gErrhandler.LastErrMsg
End Sub

Private Function GetMachine_No() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long, lngInstr As Long
Dim sData As String
Dim pData(8) As String
Dim sDoh_No As String, sYear As String
Dim sOrg_ID As String, sOrg_Center As String
Dim in_FLAG_YEARLY As String
Dim sMsgThai As String
Dim mServiceName As String
Dim in_CHECK_WAIT_APPROVE As String

Dim MachineIsWaitingForAppr As String
Dim NeedToContinue As Boolean

GetMachine_No = False

   sDoh_No = Trim$(Replace(MskMachine.Text, "-", ""))
   sYear = Trim$(lblYear.Caption)
   Call SplitOrg_Tag(sOrg_ID, sOrg_Center)
   If bModeDaliy Then in_FLAG_YEARLY = FLAG_Y Else in_FLAG_YEARLY = FLAG_N
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "FLAG_YEARLY", in_FLAG_YEARLY) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", sYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DOH_NO", sDoh_No) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", sOrg_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_CENTER", gUser.Org_Center) Then GoTo BEFORE_EXIT
   
NEED_CONTINUE:
      If NeedToContinue Then
         in_CHECK_WAIT_APPROVE = "N"
      Else
         in_CHECK_WAIT_APPROVE = "Y"
      End If
   
   If Not SASDAddVar(gSASc, pSASD, "CHECK_WAIT_APPROVE", in_CHECK_WAIT_APPROVE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", txtYear.Text) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSASc, "E5_GetEquip", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   ' กรณี ต้องการเพิ่มเครื่องจักรที่มีสถานะรออนุมัติจำหน่าย
   
   MachineIsWaitingForAppr = SASDGetValue(gSASc, rcode, "DIS_WAIT_APPR")
   If MachineIsWaitingForAppr = "Y" Then ' YES
      If MsgBox("เครื่องจักรกลมีสถานะเสนออนุมัติจำหน่าย ต้องการเพิ่มหรือไม่", vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbYes Then
         NeedToContinue = True
         GoTo NEED_CONTINUE
      Else
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT
   
   ' #######################################################
   
   pData(0) = SASDGetValue(gSASc, rcode, "DOH_ID")
   pData(1) = SASDGetValue(gSASc, rcode, "DOH_DESC")
   pData(2) = SASDGetValue(gSASc, rcode, "EQ_TYPE_CODE")
   pData(3) = SASDGetValue(gSASc, rcode, "EQ_MAKE_NAME")
   pData(4) = SASDGetValue(gSASc, rcode, "EQ_MODEL_NAME")
   pData(5) = SASDGetValue(gSASc, rcode, "OWNER_ORG_ID")
   pData(6) = SASDGetValue(gSASc, rcode, "ORG_CODE_SCODE")
   pData(7) = SASDGetValue(gSASc, rcode, "EXCEED")
   pData(8) = Format_Number(SASDGetValue(gSASc, rcode, "AMOUNT"))
   
   pData(6) = Format_OrgAddress(pData(6), True)
   pData(7) = Format_Number(pData(7), 0, False)
   
   txtMeter.Text = SASDGetValue(gSASc, rcode, "METER_LAST_T")
   
    'DOH_ID|ORG_CODE_SCODE|OWNER_ORG_ID|EXCEED
   DohID = Trim$(pData(0))
   MskMachine.tag = Trim$(pData(0)) & "|" & Trim$(pData(6)) & "|" & Trim$(pData(5)) & "|" & Trim$(pData(7))
   txtMachineDesc.Text = pData(1)
   txtMachineDesc.tag = pData(3) & "/" & pData(4)
   lblAmount.Caption = "ซ่อมปรับปรุงสภาพ" & " " & pData(8) & " " & "บาท"
   
   RepairBudgetAmount = val(UnFormat_Number(pData(8)))
   
   GetMachine_No = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetMachine_No")
   err.Raise gErrhandler.LastErrNo, "GetMachine_No", gErrhandler.LastErrMsg
End Function

Private Sub SplitMachine_Tag(ByRef sDoh_ID As String, ByRef sOrg_subcode As String, ByRef sOrg_ID As String, ByRef sExceed As String)
On Error GoTo ErrHandle
Dim sData As String
Dim ASplit As Variant
'DOH_ID|ORG_CODE_SCODE|OWNER_ORG_ID|EXCEED
sData = Trim$(MskMachine.tag)
ASplit = Split(sData, "|")
sDoh_ID = ASplit(0)
sOrg_subcode = ASplit(1)
sOrg_ID = ASplit(2)
sExceed = ASplit(3)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetOrg_Tag")
   err.Raise gErrhandler.LastErrNo, "SetOrg_Tag", gErrhandler.LastErrMsg
End Sub


Private Function Validate_Detail(ByVal blncmdAdd As Boolean) As Boolean
On Error GoTo ErrHandle
Validate_Detail = False
Dim sFormat As String
Dim lngResult As Long
Dim dblRepairBudgetAmt As Double

'If bModeDaliy Then   ' ประจำปี
   
   If Trim$(txtPriority.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ความสำคัญ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtPriority.Enabled Then txtPriority.SetFocus
      GoTo BEFORE_EXIT
   Else
      If Not CheckNumberFloating(txtPriority.Text, "999999999") Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "ความสำคัญ", " [ตัวเลขไม่เกิน 9 หลัก]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtPriority.Enabled Then txtPriority.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
'End If
    
   If Not Validate_MskMachine(MskMachine, True, "หมายเลขเครื่องจักรกล") Then
      mLock.UnlockUI
      If MskMachine.Enabled Then MskMachine.SetFocus
      GoTo BEFORE_EXIT
   Else
      If blncmdAdd Then
   '      If Not GetMachine_No Then
         If Trim$(txtMachineDesc.Text) = "" Then
            mLock.UnlockUI
            If MskMachine.Enabled Then MskMachine.SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   
   
   If blncmdAdd Then
      lngResult = mCArray_Plan.FindItem(CONST_DOH_NO, Trim$(MskMachine.Text))
      If lngResult <> 0 Then
         If Not bModeDaliy Then  '  check ระหว่างปี
            If Trim$(mCArray_Plan.data(lngResult, CONST_FLAG_YEARLY)) = FLAG_Y Then ' ถ้าเป็นประจำปี
               If Trim$(mCArray_Plan.data(lngResult, CONST_STATUS)) = gMajorStatus.MAJOR_STATUS_APP_CODE Then     ' ถ้า status เท่ากับ A อนุมัติ
                  Call GetResMsg(0, GetMsg(Duplicate_Data, "หมายเลขเครื่องจักรกล") & "กับประจำปี" & vbNewLine & "ที่อนุมัติแล้ว", , vbExclamation, MSG_TITLE_EXCLAMATION)
                  mLock.UnlockUI
                  If MskMachine.Enabled Then MskMachine.SetFocus
                  GoTo BEFORE_EXIT
               End If
            Else
               Call GetResMsg(0, GetMsg(Duplicate_Data, "หมายเลขเครื่องจักรกล"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               If MskMachine.Enabled Then MskMachine.SetFocus
               GoTo BEFORE_EXIT
            End If
         Else  '  ประจำปี
            Call GetResMsg(0, GetMsg(Duplicate_Data, "หมายเลขเครื่องจักรกล"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If MskMachine.Enabled Then MskMachine.SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
   Else
      If Trim$(mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_DOH_NO)) <> Trim$(MskMachine.Text) Then
         Call GetResMsg(0, GetMsg(edit_Data_Fail, "หมายเลขเครื่องจักรกลเปลี่ยน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Check1.value = CHK_FALSE And Check2.value = CHK_FALSE And Check3.value = CHK_FALSE And Check4.value = CHK_FALSE And Check5.value = CHK_FALSE And _
      Check6.value = CHK_FALSE And Check7.value = CHK_FALSE And Check8.value = CHK_FALSE And Check9.value = CHK_FALSE And Check10.value = CHK_FALSE And Check11.value = CHK_FALSE And Check12.value = CHK_FALSE Then
       
      Call GetResMsg(0, GetMsg(Reguire_OptionButton, "เดือนที่ซ่อมอย่างน้อย 1 เดือน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If Check1.Enabled Then Check1.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtMeter.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "มิเตอร์"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtMeter.Enabled Then txtMeter.SetFocus
      GoTo BEFORE_EXIT
   Else
      If Not CheckNumberFloating(txtMeter.Text, "999999999") Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "มิเตอร์", " [ตัวเลขไม่เกิน 9 หลัก]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtMeter.Enabled Then txtMeter.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If val(UnFormat_Number(txtEffort.Text)) = 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, "เวลาทำการ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtEffort.Enabled Then txtEffort.SetFocus
      GoTo BEFORE_EXIT
   Else
      If Not CheckNumberFloating(txtEffort.Text, "999999999") Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "เวลาทำการ", " [ตัวเลขไม่เกิน 9 หลัก]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtEffort.Enabled Then txtEffort.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   
   If Trim$(txtEst_Repair_Expense.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ค่าจ้างซ่อม"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtEst_Repair_Expense.Enabled Then txtEst_Repair_Expense.SetFocus
      GoTo BEFORE_EXIT
   Else
      If Not CheckNumberFloating(txtEst_Repair_Expense.Text, gConstFormat_16Digit) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "ค่าจ้างซ่อม", " [ตัวเลขทศนิยม 14,2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtEst_Repair_Expense.Enabled Then txtEst_Repair_Expense.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Trim$(txtEst_Part_Expense.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ค่าอะไหล่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtEst_Part_Expense.Enabled Then txtEst_Part_Expense.SetFocus
      GoTo BEFORE_EXIT
   Else
      If Not CheckNumberFloating(txtEst_Part_Expense.Text, gConstFormat_16Digit) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "ค่าอะไหล่", " [ตัวเลขทศนิยม 14,2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtEst_Part_Expense.Enabled Then txtEst_Part_Expense.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

'   dblRepairBudgetAmt = val(Trim$(UnFormat_Number(mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_AMOUNT))))
   
   If IIf(dblRepairBudgetAmt > 0, dblRepairBudgetAmt, RepairBudgetAmount) - _
      (val(UnFormat_Number(txtEst_Repair_Expense.Text)) _
      + val(UnFormat_Number(txtEst_Part_Expense.Text))) < 0 Then
      
      Call GetResMsg(0, "เงินประมาณการของเครื่องจักรกลหมายเลข " & MskMachine.Text & " เกินกว่า วงเงินซ่อมปรับปรุงสภาพ ที่กำหนดไว้", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtEst_Repair_Expense.Enabled Then txtEst_Repair_Expense.SetFocus
      GoTo BEFORE_EXIT
   End If

Validate_Detail = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Detail")
   err.Raise gErrhandler.LastErrNo, "Validate_Detail", gErrhandler.LastErrMsg
End Function

Private Sub Add_Data_To_Grid(ByVal blnAdd As Boolean)
On Error GoTo ErrHandle
Dim iRow As Long
Dim pData(CONST_COL_COUNT - 1) As String

pData(CONST_EQ_ORDER) = Trim$(txtPriority.Text)
pData(CONST_DOH_NO) = Trim$(MskMachine.Text)
pData(CONST_DOH_NAME) = Trim$(txtMachineDesc.Text)
pData(CONST_EFFORT) = Trim$(txtEffort.Text)
pData(CONST_EST_REPAIR_EXPENSE) = Format_Number(Trim$(txtEst_Repair_Expense.Text), 2, True)
pData(CONST_EST_PART_EXPENSE) = Format_Number(Trim$(txtEst_Part_Expense.Text), 2, True)
pData(CONST_REMARK_REQ) = Trim$(txtReMark_Req.Text)
pData(CONST_METER) = Trim$(txtMeter.Text)
If Check1.value Then pData(CONST_MONTH1) = gConstREPAIR_VALUE Else pData(CONST_MONTH1) = ""
If Check2.value Then pData(CONST_MONTH2) = gConstREPAIR_VALUE Else pData(CONST_MONTH2) = ""
If Check3.value Then pData(CONST_MONTH3) = gConstREPAIR_VALUE Else pData(CONST_MONTH3) = ""
If Check4.value Then pData(CONST_MONTH4) = gConstREPAIR_VALUE Else pData(CONST_MONTH4) = ""
If Check5.value Then pData(CONST_MONTH5) = gConstREPAIR_VALUE Else pData(CONST_MONTH5) = ""
If Check6.value Then pData(CONST_MONTH6) = gConstREPAIR_VALUE Else pData(CONST_MONTH6) = ""
If Check7.value Then pData(CONST_MONTH7) = gConstREPAIR_VALUE Else pData(CONST_MONTH7) = ""
If Check8.value Then pData(CONST_MONTH8) = gConstREPAIR_VALUE Else pData(CONST_MONTH8) = ""
If Check9.value Then pData(CONST_MONTH9) = gConstREPAIR_VALUE Else pData(CONST_MONTH9) = ""
If Check10.value Then pData(CONST_MONTH10) = gConstREPAIR_VALUE Else pData(CONST_MONTH10) = ""
If Check11.value Then pData(CONST_MONTH11) = gConstREPAIR_VALUE Else pData(CONST_MONTH11) = ""
If Check12.value Then pData(CONST_MONTH12) = gConstREPAIR_VALUE Else pData(CONST_MONTH12) = ""
pData(CONST_TOTAL) = val(Format_Number(pData(CONST_EST_REPAIR_EXPENSE), 2, False)) + val(Format_Number(pData(CONST_EST_PART_EXPENSE), 2, False))
pData(CONST_TOTAL) = Format_Number(pData(CONST_TOTAL), 2, True)


If blnAdd Then
   Call SplitMachine_Tag(pData(CONST_DOH_ID), pData(CONST_OWNER_ORG_CODE_SCODE), pData(CONST_OWNER_ORG_ID), pData(CONST_EXCEED))
   pData(CONST_STATUS) = gMajorStatus.MAJOR_STATUS_WAIT_CODE
   pData(CONST_STATUS_NAME) = gMajorStatus.MAJOR_STATUS_WAIT_NAME
   If val(Trim$(pData(CONST_EXCEED))) > 0 Then
      pData(CONST_EXCEED_NAME) = gConstFLAG_EXCEED_Y
   Else
      pData(CONST_EXCEED_NAME) = gConstFLAG_EXCEED_N
   End If
   pData(CONST_EQ_MAKE_NAME_MODEL_NAME) = txtMachineDesc.tag
   pData(CONST_MAJOR_ID) = Format_Machine(pData(CONST_DOH_NO), False)  ' case Add Major_ID เก็บ หมายเลขเครื่องจักรกล
   
   If bModeDaliy Then
      pData(CONST_FLAG_YEARLY) = FLAG_Y
      pData(CONST_FLAG_YEARLY_NAME) = gConstFLAG_YEARLY_Y
   Else
      pData(CONST_FLAG_YEARLY) = FLAG_N
      pData(CONST_FLAG_YEARLY_NAME) = gConstFLAG_YEARLY_N
   End If
   
   mCArray_Plan.Add pData
   mCGridEx_Plan.Rebind
   grdEX_Plan.row = grdEX_Plan.ItemCount
   
Else
   iRow = grdEX_Plan.row
   mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_EQ_ORDER) = pData(CONST_EQ_ORDER)
   mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_EFFORT) = pData(CONST_EFFORT)
   mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_EST_REPAIR_EXPENSE) = pData(CONST_EST_REPAIR_EXPENSE)
   mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_EST_PART_EXPENSE) = pData(CONST_EST_PART_EXPENSE)
   mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_REMARK_REQ) = pData(CONST_REMARK_REQ)
   mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_METER) = pData(CONST_METER)
   mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_MONTH1) = pData(CONST_MONTH1)
   mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_MONTH2) = pData(CONST_MONTH2)
   mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_MONTH3) = pData(CONST_MONTH3)
   mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_MONTH4) = pData(CONST_MONTH4)
   mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_MONTH5) = pData(CONST_MONTH5)
   mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_MONTH6) = pData(CONST_MONTH6)
   mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_MONTH7) = pData(CONST_MONTH7)
   mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_MONTH8) = pData(CONST_MONTH8)
   mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_MONTH9) = pData(CONST_MONTH9)
   mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_MONTH10) = pData(CONST_MONTH10)
   mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_MONTH11) = pData(CONST_MONTH11)
   mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_MONTH12) = pData(CONST_MONTH12)
   mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_TOTAL) = pData(CONST_TOTAL)
   mCGridEx_Plan.Rebind
   grdEX_Plan.row = iRow
End If


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Add_Data_To_Grid")
   err.Raise gErrhandler.LastErrNo, "Add_Data_To_Grid", gErrhandler.LastErrMsg
End Sub

Private Sub cmdEditDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

'************** Mode add **********
If mScreenDetailMode.Mode = Add Then
   If Not Validate_Detail(True) Then GoTo BEFORE_EXIT
   Call Add_Data_To_Grid(True)
   Call SumPrice_Est
   Call ClearData_Detail
   mLock.UnlockUI
   If bModeDaliy Then ' ประจำปี
      If txtPriority.Enabled Then txtPriority.SetFocus
   Else
      If MskMachine.Enabled Then MskMachine.SetFocus
   End If
   GoTo BEFORE_EXIT
End If

'************** Mode Edit **********
If Not Validate_Detail(False) Then GoTo BEFORE_EXIT
Call Add_Data_To_Grid(False)
Call SumPrice_Est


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

Private Sub SumPrice_Est()
On Error GoTo ErrHandle
Dim i As Long
Dim dblTotal As Double

For i = 1 To mCArray_Plan.ItemCount
   dblTotal = dblTotal + val(Format_Number(Trim$(mCArray_Plan.data(i, CONST_TOTAL)), 2, False))
Next

txtTotal.Text = Format_Number(CStr(dblTotal), 2, True)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SumPrice_Est")
   err.Raise gErrhandler.LastErrNo, "SumPrice_Est", gErrhandler.LastErrMsg
End Sub

Private Sub cmdFind_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ShowPopUpMachine
   
   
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
   
   frmEMSS_301.gCase = gConstCaseE5
'   frmEMSS_301.LockOrg = True
   frmEMSS_301.show vbModal
   
   If frmEMSS_301.gConfirm Then
               
      sMachine = frmEMSS_301.gDOH_NO
      DohID = frmEMSS_301.gDOH_ID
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

Private Function CheckFlagYearly() As Boolean
On Error GoTo ErrHandle
Dim Frm As frmEMSS501_2
Set Frm = New frmEMSS501_2

Frm.show vbModal
CheckFlagYearly = Frm.gOptionAll
Unload Frm

BEFORE_EXIT:
   If Not Frm Is Nothing Then Set Frm = Nothing
   Exit Function
ErrHandle:
   If Not Frm Is Nothing Then Set Frm = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpYearly")
   err.Raise gErrhandler.LastErrNo, "ShowPopUpYearly", gErrhandler.LastErrMsg
End Function

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
    If Not mLock.LockUI Then
        Exit Sub
    End If
Dim errcode As Long
Dim mClsReport As clsReport
Dim sDateTime As String
Dim mFlagAll As String
Dim mCArryAllDetail As CGrdArray
   
   If bModeDaliy Then ' ประจำปี
      mFlagAll = FLAG_Y
   Else
      If CheckFlagYearly Then mFlagAll = FLAG_A Else mFlagAll = FLAG_N
   End If
 
   Set mCArryAllDetail = New CGrdArray
   Call mCArryAllDetail.init(CONST_COL_COUNT_D)
   sDateTime = GetServerUserDate

   If mFlagAll = FLAG_A Then
      Call mClsPlan_D_REPORT.ActionAllData(mCArryAllDetail)
      Set mClsReport = New clsRptEMSF501
'************** load form preview *******************
      Load frmPreview
      If Not LoadData_Plan_Report(errcode) Then GoTo BEFORE_EXIT
      mClsReport.CGridArrayIndex = 0    ' master
      Set mClsReport.CGridArray = mCArray_Plan_REPORT
      mClsReport.CGridArrayIndex = 1    ' All Detail
      Set mClsReport.CGridArray = mCArryAllDetail
      Set mClsReport.VSPrinter = frmPreview.mSVSP
      Call mClsReport.AddParam(lblOrg_Code.Caption, "ORG_code_and_name")
      Call mClsReport.AddParam(sDateTime, "DATE_TIME")
      Call mClsReport.AddParam(lblYear.Caption, "YEAR_REPORT")
      Call mClsReport.AddParam(mFlagAll, "FLAG_ALL")
      Call mClsReport.AddParam(SignName, "SIGNNAME")
      Call mClsReport.AddParam(SignPos, "SIGNPOS")
      Call mClsReport.AddParam(signDate, "SIGNDATE")
      Call mClsReport.AddParam(PSName, "PSNAME")
      Call mClsReport.AddParam(PSPos, "PSPOS")
      Call mClsReport.AddParam(PSDate, "PSDATE")
'************* Preview Report *********************
      If Not mClsReport.Previews(errcode) Then GoTo BEFORE_EXIT
'************** Show Report ************************
      Call Openform_Child(frmPreview, frmMain.hwnd, True)
   Else
      Call mClsPlan_D.ActionAllData(mCArryAllDetail)
      Set mClsReport = New clsRptEMSF501
'************** load form preview *******************
      Load frmPreview
      mClsReport.CGridArrayIndex = 0    ' master
      Set mClsReport.CGridArray = mCArray_Plan
      mClsReport.CGridArrayIndex = 1    ' All Detail
      Set mClsReport.CGridArray = mCArryAllDetail
      Set mClsReport.VSPrinter = frmPreview.mSVSP
      Call mClsReport.AddParam(mFlagAll, "FLAG_ALL")
      Call mClsReport.AddParam(val(txtSeqeunce.Text), "PERIOD")
      Call mClsReport.AddParam(SignName, "SIGNNAME")
      Call mClsReport.AddParam(SignPos, "SIGNPOS")
      Call mClsReport.AddParam(signDate, "SIGNDATE")
      Call mClsReport.AddParam(PSName, "PSNAME")
      Call mClsReport.AddParam(PSPos, "PSPOS")
      Call mClsReport.AddParam(PSDate, "PSDATE")
      Call mClsReport.AddParam(lblOrg_Code.Caption, "ORG_code_and_name")
      Call mClsReport.AddParam(sDateTime, "DATE_TIME")
      Call mClsReport.AddParam(lblYear.Caption, "YEAR_REPORT")
'************* Preview Report *********************
      If Not mClsReport.Previews(errcode) Then GoTo BEFORE_EXIT
'************** Show Report ************************
      Call Openform_Child(frmPreview, frmMain.hwnd, True)
End If
BEFORE_EXIT:
   If Not mCArryAllDetail Is Nothing Then Set mCArryAllDetail = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mCArryAllDetail Is Nothing Then Set mCArryAllDetail = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrint_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub

Private Sub cmdPrintDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim mClsReport As clsReport
Dim mFlagAll As String
Dim sOrg_ID As String, sOrg_Center As String
Dim errcode As Long

   If bModeDaliy Then ' ประจำปี
      mFlagAll = FLAG_Y
   Else
      If CheckFlagYearly Then mFlagAll = FLAG_A Else mFlagAll = FLAG_N
   End If

    Set mClsReport = New clsRptEMSF501d
'**************  Load Form Preview **************
   Load frmPreview
   Set mClsReport.VSPrinter = frmPreview.mSVSP
   Call mClsReport.AddParam("EMSS501", "FORM")
   Call mClsReport.AddParam(val(txtSeqeunce.Text), "PERIOD")
   Call mClsReport.AddParam(mFlagAll, "FLAG_ALL")
   Call mClsReport.AddParam(lblOrg_Code.Caption, "ORG_CODE_AND_NAME")
   Call SplitOrg_Tag(sOrg_ID, sOrg_Center)
   Call mClsReport.AddParam(sOrg_ID, "ORG_ID")
   Call mClsReport.AddParam(lblYear.Caption, "YEAR_REPORT")
   Call mClsReport.AddParam(GetServerUserDate, "DATE_TIME")
   Call mClsReport.AddParam(SignName, "SIGNNAME")
   Call mClsReport.AddParam(SignPos, "SIGNPOS")
   Call mClsReport.AddParam(signDate, "SIGNDATE")
   Call mClsReport.AddParam(PSName, "PSNAME")
   Call mClsReport.AddParam(PSPos, "PSPOS")
   Call mClsReport.AddParam(PSDate, "PSDATE")
'***************** Preview Report *****************
   If Not mClsReport.Previews(errcode) Then GoTo BEFORE_EXIT
'**************** Show Report **********************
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
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrintDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub

Private Sub cmdRepair_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

 Call ShowSystem_Repair

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdRepair_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ShowSystem_Repair()
On Error GoTo ErrHandle
Dim errcode As Long
Dim Frm As frmEMSS501_1
Dim mArraySystem_Repair As CGrdArray

Set mArraySystem_Repair = New CGrdArray
Call mArraySystem_Repair.init(CONST_COL_COUNT_REPAIR)
If Not LoadData_SystemRepair(errcode, mArraySystem_Repair) Then GoTo BEFORE_EXIT
Set Frm = New frmEMSS501_1

If Trim$(mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_DOH_NO)) <> "" And cmdAddDetail.Enabled Then
   Frm.gDOH_NO = Trim$(mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_DOH_NO))
   Frm.gDOH_NAME = Trim$(mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_DOH_NAME))
Else
    Frm.gDOH_NO = MskMachine.Text
    Frm.gDOH_NAME = txtMachineDesc.Text
End If

Set Frm.gArrayAction = mArraySystem_Repair
Frm.show vbModal
If Frm.gConfirmOK Then
   Call Make_PopUp_RepairSystem(mArraySystem_Repair)
End If
Unload Frm

BEFORE_EXIT:
   If Not Frm Is Nothing Then Set Frm = Nothing
   Exit Sub
ErrHandle:
   If Not Frm Is Nothing Then Set Frm = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "ShowSystem_Repair")
   err.Raise gErrhandler.LastErrNo, "ShowSystem_Repair", gErrhandler.LastErrMsg
End Sub

Private Sub Make_PopUp_RepairSystem(ByRef mArrayAction As CGrdArray)
On Error GoTo ErrHandle
Dim sMajor_ID As String
Dim i As Long
Dim pData() As String

If grdEX_Plan.row >= 1 And cmdAddDetail.Enabled Then
   sMajor_ID = Trim$(mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_MAJOR_ID))
Else
   sMajor_ID = Replace(MskMachine.Text, "-", "")
End If

Call Delete_Plan_D(sMajor_ID)
mCArray_Plan_D.Clear
mCGridEx_Plan_D.Rebind
ReDim pData(CONST_COL_COUNT_D - 1) As String

For i = 1 To mArrayAction.ItemCount
   If val(Trim$(mArrayAction.data(i, CONST_SELECT_REPAIR))) <> 0 Then
      pData(CONST_EQ_SYSTEM_CODE_D) = Trim$(mArrayAction.data(i, CONST_EQ_SYSTEM_CODE_REPAIR))
      pData(CONST_REPAIR_D) = gConstREPAIR_VALUE
      pData(CONST_EQ_SYSTEM_ID_D) = Trim$(mArrayAction.data(i, CONST_EQ_SYSTEM_ID_REPAIR))
      pData(CONST_MAJOR_ID_D) = sMajor_ID
      mCArray_Plan_D.Add pData
   End If
Next
Call mClsPlan_D.AddDataArray(sMajor_ID, mCArray_Plan_D)
mCGridEx_Plan_D.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Make_PopUp_RepairSystem")
   err.Raise gErrhandler.LastErrNo, "Make_PopUp_RepairSystem", gErrhandler.LastErrMsg
End Sub

Private Function LoadData_SystemRepair(ByRef errcode As Long, ByRef mArraySystemRepair As CGrdArray) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim rowCount As Long
Dim sData As String, sGetValue As String
Dim in_ORG_ID As String, in_BUDGET_YEAR As String
Dim in_DOH_ID As String, in_ORG_CENTER As String
Dim pData() As String
Dim i As Long, lngResult As Long
Dim mServiceName As String
LoadData_SystemRepair = False

Call SplitOrg_Tag(in_ORG_ID, in_ORG_CENTER)
in_BUDGET_YEAR = Trim$(lblYear.Caption)

If mCArray_Plan.ItemCount > 0 Then
   in_DOH_ID = Trim$(mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_DOH_ID))
Else
   If txtMachineDesc.Text <> "" Then
      in_DOH_ID = DohID
   Else
      Call GetResMsg(0, GetMsg(Missing_Data, lbl1.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      MskMachine.SetFocus
      GoTo BEFORE_EXIT
   End If
End If

pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
'If Not SASDAddVar(gSASc, pSASD, "ORG_ID", in_ORG_ID) Then GoTo BEFORE_EXIT
'If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", in_BUDGET_YEAR) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "DOH_ID", in_DOH_ID) Then GoTo BEFORE_EXIT

If Not modUtil.CallService(gSASc, "E5_LstEquipSystemRep", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT

'mServiceName = "E5_LstEquipSystemRep"
'If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
'   GoTo BEFORE_EXIT
'End If
'If rcode <= 0 Then
'   Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'   Call EndProgram
'   GoTo BEFORE_EXIT
'End If
'
'sData = gSASc.SASDGetValue(rcode, "RET_CODE")
'If val(sData) = RET_DATA_NOT_FOUND Then
'   ErrCode = ERR_CODE_NO_DATA
'   Call GetResMsg(0, GetMsg(No_Data_Found), , vbInformation, MSG_TITLE_INFORMATION)
'   GoTo BEFORE_EXIT
'ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
'   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
'   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
'   GoTo BEFORE_EXIT
'End If

sData = gSASc.SASDGetValue(rcode, ROW_COUNT)
rowCount = val(sData)
ReDim pData(CONST_COL_COUNT_REPAIR - 1) As String

For i = 0 To rowCount - 1
   
   pData(CONST_EQ_SYSTEM_CODE_REPAIR) = SASDGetValue_Array(gSASc, rcode, "EQ_SYSTEM_CODE", i)
   pData(CONST_EQ_SYSTEM_NAME_REPAIR) = SASDGetValue_Array(gSASc, rcode, "EQ_SYSTEM_NAME", i)
   pData(CONST_EQUIP_IND_ID_REPAIR) = SASDGetValue_Array(gSASc, rcode, "EQUIP_IND_ID", i)
   pData(CONST_EQ_SYSTEM_ID_REPAIR) = SASDGetValue_Array(gSASc, rcode, "EQ_SYSTEM_ID", i)
   pData(CONST_FLAG_REPAIR_REPAIR) = SASDGetValue_Array(gSASc, rcode, "FLAG_REPAIR", i)
   
   If val(Trim$(pData(CONST_EQUIP_IND_ID_REPAIR))) = -1 Then
      pData(CONST_EQUIP_IND_ID_REPAIR) = ""
   End If
   
   lngResult = mCArray_Plan_D.FindItem(CONST_EQ_SYSTEM_CODE_D, Trim$(pData(CONST_EQ_SYSTEM_CODE_REPAIR)))
   If lngResult <> 0 Then
      pData(CONST_SELECT_REPAIR) = "-1"
   Else
      pData(CONST_SELECT_REPAIR) = "0"
   End If
  
   mArraySystemRepair.Add pData
Next

LoadData_SystemRepair = True


BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData_SystemRepair")
   err.Raise gErrhandler.LastErrNo, "LoadData_SystemRepair", gErrhandler.LastErrMsg
End Function

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim mblnAllOrg As Boolean
   If Not Chk_Org(mblnAllOrg) Then
      Call MsgBox("หน่วยงานนี้ไม่สามารถค้นหาได้", vbInformation, MSG_TITLE_INFORMATION)
      GoTo BEFORE_EXIT
   End If
   Call ShowPopUp(mblnAllOrg)
   
   stbMainMenu.Selected(1) = False
   stbMainMenu.Selected(0) = True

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

Private Sub SetOrg_Tag(ByVal sOrg_ID As String, ByVal sOrg_Center As String)
On Error GoTo ErrHandle

lblOrg_Code.tag = sOrg_ID & "|" & gUser.Org_Center

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetOrg_Tag")
   err.Raise gErrhandler.LastErrNo, "SetOrg_Tag", gErrhandler.LastErrMsg
End Sub

Private Sub SplitOrg_Tag(ByRef sOrg_ID As String, ByRef sOrg_Center As String)
On Error GoTo ErrHandle
Dim sData As String
Dim ASplit As Variant
sData = Trim$(lblOrg_Code.tag)
ASplit = Split(sData, "|")
sOrg_ID = ASplit(0)
sOrg_Center = ASplit(1)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SplitOrg_Tag")
   err.Raise gErrhandler.LastErrNo, "SplitOrg_Tag", gErrhandler.LastErrMsg
End Sub

Private Sub ShowPopUp(ByVal mblnAllOrg As Boolean)
On Error GoTo ErrHandle
Dim Frm As frmEMSS501s
Dim sOrg_ID As String
Dim sOrg_Code As String
Dim sOrg_name As String
Dim sOrg_Center As String
Dim sPeriod As String
Dim sYear As String
Dim sMajor_ID As String
Dim mFlagYearly As String
Dim errcode As Long
Set Frm = New frmEMSS501s
Frm.gCase = gConstCaseE5_EMSS501
Frm.gAllOrg = mblnAllOrg
Frm.gOrg_Code = gUser.Org_Code & "-" & gUser.Org_SubCode
Frm.gOrg_Name = gUser.ORG_NAME
Frm.gOrg_ID = gUser.ORG_ID

If FlagInsertBetweenYear Then
   Frm.gFrom502 = True
Else
   Frm.gFrom501 = True
End If

Load Frm
Frm.show vbModal
If Frm.gConfirm Then
   sOrg_ID = Frm.gOrg_ID
   sOrg_Code = Frm.gOrg_Code
   sOrg_name = Frm.gOrg_Name
   sOrg_Center = Frm.gOrg_Center
   sPeriod = Frm.gPeriod
   lMax_Peraid = sPeriod
   sYear = Frm.gYear
   lYear = sYear
   If val(sPeriod) > 0 Then
      FlagInsertBetweenYear = True
   End If
   
   lblOrg_Code.Caption = sOrg_Code & " : " & sOrg_name
   Call SetOrg_Tag(sOrg_ID, sOrg_Center)
   If bModeDaliy Then  ' ประจำปี
      mFlagYearly = "Y"
   Else
      mFlagYearly = "A"
   End If
   Unload Frm
   Me.MousePointer = 11
   Screen.MousePointer = 11
   If Not LoadData_Plan(errcode, mFlagYearly, sYear, sOrg_ID) Then GoTo BEFORE_EXIT
   Call Chk_Enable_Master(errcode)
   If grdEX_Plan.ItemCount > 0 Then grdEX_Plan.row = 1
   Call FillData
   If errcode <> ERR_CODE_NO_DATA Then
      lblYear.Caption = sYear
      mLock.UnlockUI
'      If grdEX_Plan.enabled Then grdEX_Plan.SetFocus
   End If
   
Else
   Unload Frm
End If

BEFORE_EXIT:
   Me.MousePointer = 0
   Screen.MousePointer = 0
   If Not Frm Is Nothing Then Set Frm = Nothing
   Exit Sub
ErrHandle:
   Me.MousePointer = 0
   Screen.MousePointer = 0
   If Not Frm Is Nothing Then Set Frm = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUp")
   err.Raise gErrhandler.LastErrNo, "ShowPopUp", gErrhandler.LastErrMsg
End Sub

Private Function Chk_Org(ByRef blnAllOrg As Boolean) As Boolean
On Error GoTo ErrHandle

Chk_Org = False

If gUser.Org_Center = gOrgCenter.Org_Center_Y_Code Then    '     ให้ค้นหาได้ทุกหน่วยงาน
   If gUser.Org_Level = gOrgLevel.Region And gUser.ORG_TASK = gOrgTask.Support Then       'R  And S
      blnAllOrg = True
      Chk_Org = True
      GoTo BEFORE_EXIT
   Else
      GoTo BEFORE_EXIT
   End If
End If

If gUser.Org_Level = gOrgLevel.Region Then    'R
   If gUser.ORG_TASK <> gOrgTask.Maintenance Then    ' "M"
      Chk_Org = False
      GoTo BEFORE_EXIT
   Else
      blnAllOrg = False
      Chk_Org = True
      GoTo BEFORE_EXIT
   End If
End If

If gUser.Org_Level = gOrgLevel.Province Then   ' "P"
   If gUser.ORG_TASK <> gOrgTask.Constract Then     ' "C"
      Chk_Org = False
      GoTo BEFORE_EXIT
   Else
      blnAllOrg = False
      Chk_Org = True
      GoTo BEFORE_EXIT
   End If
End If


BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Chk_Org")
   err.Raise gErrhandler.LastErrNo, "Chk_Org", gErrhandler.LastErrMsg
End Function

Private Sub Chk_Enable_Master(ByVal errcode As Long)
On Error GoTo ErrHandle

If errcode = ERR_CODE_NO_DATA Then
   If bModeDaliy Then  ' ประจำปี
      cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
      'cmdAdd.Visible = True
   Else  'ระหว่างปี
      cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
      cmdAdd.Visible = True
   End If
   cmdEdit.Enabled = False
   cmdDelete.Enabled = False
   cmdPrint.Enabled = False
   cmdPrintDetail.Enabled = False
   cmdSearch.Enabled = cBoolTag(cmdSearch.tag)
   cmdEdit.Visible = False
   cmdDelete.Visible = False
   cmdPrint.Visible = False
   cmdPrintDetail.Visible = False
   cmdSearch.Visible = True
   mScreenMasterMode.Mode = Initial
Else

   If bModeDaliy Then  ' ประจำปี
      cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
      cmdAdd.Visible = False
      cmdDelete.Enabled = cBoolTag(cmdDelete.tag)
      cmdDelete.Visible = True
   Else  'ระหว่างปี
      cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
      cmdAdd.Visible = True
      cmdDelete.Enabled = cBoolTag(cmdDelete.tag)
      cmdDelete.Visible = True
   End If
   
   cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
   cmdPrint.Enabled = cBoolTag(cmdPrint.tag)
   cmdPrintDetail.Enabled = cBoolTag(cmdPrintDetail.tag)
   cmdSearch.Enabled = cBoolTag(cmdSearch.tag)
   cmdEdit.Visible = True
   cmdPrint.Visible = True
   cmdPrintDetail.Visible = True
   cmdSearch.Visible = True
   mScreenMasterMode.Mode = Ready
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Chk_Enable_Master")
   err.Raise gErrhandler.LastErrNo, "Chk_Enable_Master", gErrhandler.LastErrMsg
End Sub

Private Sub SetModeDaliy()
On Error GoTo ErrHandle
  If bModeDaliy Then
      FlagInsertBetweenYear = False
      frmMain.lblScreenName.Caption = TITLE_NAME
      fraChangeBudget.Visible = True
      txtSeqeunce.Visible = False
      Label15.Visible = False
      txtYear.Enabled = True
      cmdAdd.Caption = "เพิ่ม"
   Else
      FlagInsertBetweenYear = True
      frmMain.lblScreenName.Caption = TITLE_NAME2
      fraChangeBudget.Visible = True
      txtYear.Enabled = True
      txtSeqeunce.Enabled = False
      cmdAdd.Caption = "เพิ่ม"
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetModeDaliy")
   err.Raise gErrhandler.LastErrNo, "SetModeDaliy", gErrhandler.LastErrMsg
End Sub

Private Sub chkStatus()
On Error GoTo ErrHandle
   
   Select Case mDocSTATUS
      Case "O"
         cmdSend.Visible = mScreenMasterMode.Mode = Ready
         cmdSend.Enabled = cBoolTag(cmdSend.tag) And mScreenMasterMode.Mode = Ready
         cmdCancelSend.Visible = False
         cmdEdit.Enabled = cBoolTag(cmdEdit.tag) And (mScreenMasterMode.Mode <> Edit)
         cmdDelete.Enabled = cBoolTag(cmdDelete.tag)
         
      Case "C"
         cmdCancelSend.Visible = mScreenMasterMode.Mode = Ready
         cmdCancelSend.Enabled = cBoolTag(cmdCancelSend.tag) And mScreenMasterMode.Mode = Ready And (gUser.Org_Center = "Y")
         cmdSend.Visible = False
         
         cmdEdit.Enabled = cBoolTag(cmdEdit.tag) And (gUser.Org_Center = "Y") And (mScreenMasterMode.Mode <> Edit)
         
         cmdDelete.Enabled = cBoolTag(cmdDelete.tag) And (gUser.Org_Center = "Y")
      Case ""
         cmdSend.Visible = False
         cmdCancelSend.Visible = False
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChkStatus")
   err.Raise gErrhandler.LastErrNo, "ChkStatus", gErrhandler.LastErrMsg
End Sub
Private Sub cmdSend_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim errcode As Long
   Dim mFlagYearly  As String

   Dim sOrgId As String
   Dim sOrgCenter As String
   
   If MsgBox("ต้องการส่งส่วนกลางหรือไม่", vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   If bModeDaliy Then  ' ประจำปี
      mFlagYearly = "Y"
   Else
      mFlagYearly = "A"
   End If
   
   If Not ApprPlanRepair("S") Then GoTo BEFORE_EXIT

   Call SplitOrg_Tag(sOrgId, sOrgCenter)
   If Not LoadData_Plan(errcode, mFlagYearly, Trim$(txtYear.Text), sOrgId) Then GoTo BEFORE_EXIT
   
   Call Chk_Enable_Master(errcode)
   If grdEX_Plan.ItemCount > 0 Then grdEX_Plan.row = 1
   Call FillData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSend_Click")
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
   Call SetTab
   Call Refresh_Tab_Control(Me)
   txtTotal.Locked = True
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

Private Function bSetUI(enScrMode As Enum_ScrMode) As Boolean
On Error GoTo ErrHandle

   Call chkStatus

   Dim UI As control
   Dim i As Integer
   grdEX_Plan.Enabled = True
   Select Case enScrMode
      Case Enum_ScrMode.Initial
      
         cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
         cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
         cmdDelete.Enabled = False: cmdSearch.Enabled = False
         cmdPrint.Enabled = False: cmdPrintDetail.Enabled = False
         cmdEdit.Visible = False
         cmdDelete.Visible = False: cmdSearch.Visible = True
         cmdPrint.Visible = False: cmdSave.Visible = False
         cmdCancel.Visible = False: cmdExit.Visible = True
         cmdPrintDetail.Visible = False
        ' ประจำปี
         cmdAdd.Visible = True
         mDocSTATUS = ""
         
         For Each UI In Controls
            If TypeOf UI Is SmartTextBox Then
                  UI.Locked = True
                  UI.TabStop = False
                  If UI.name = "txtYear" Then
                     UI.Locked = False
                  Else
                     UI.Text = ""
                     UI.tag = ""
                  End If
            ElseIf TypeOf UI Is Label Then
               If UI.name = lblYear.name Or UI.name = txtTotal.name Then
                  UI.Caption = ""
                  UI.tag = ""
               End If
            ElseIf TypeOf UI Is CheckBox Then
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
               End If
            ElseIf TypeOf UI Is CommandButton Then
               If UI.name = cmdAdd.name Or UI.name = cmdExit.name Or UI.name = cmdSearch.name Then
                  UI.Enabled = cBoolTag(UI.tag)
               ElseIf UI.name = cmdFind.name Then
                  UI.Enabled = False
               Else
                  UI.Enabled = False
               End If
            ElseIf TypeOf UI Is ComboSelect Then
               UI.Enabled = False
               UI.Text = ""
            End If
         Next
         
If bModeDaliy Then cmdAdd.Visible = False
      Case Enum_ScrMode.Add
      
         cmdAdd.Enabled = False
         cmdSave.Enabled = True
         cmdCancel.Enabled = True
         cmdEdit.Visible = False
         cmdDelete.Visible = False
         cmdSearch.Visible = False
         cmdPrint.Visible = False
         cmdPrintDetail.Visible = False
         cmdSave.Visible = True
         cmdCancel.Visible = True
         cmdExit.Visible = False
         
         For Each UI In Controls
            If TypeOf UI Is SmartTextBox Then
               If UI.name <> txtUsrCreate.name And UI.name <> txtUsrCreateDate.name And _
                  UI.name <> txtUsrUpdate.name And UI.name <> txtUsrUpdateDate.name And _
                  UI.name <> txtMachineDesc.name And UI.name <> txtYear.name Then
                     UI.Locked = False
                     UI.TabStop = True
                     UI.Text = ""
                     UI.tag = ""
               ElseIf UI.name <> txtYear.name Then
                  UI.Locked = True
                  UI.TabStop = False
                  UI.Text = ""
                  UI.tag = ""
               End If
               If UI.name = "txtYear" Then
                  UI.Locked = True
               End If
            ElseIf TypeOf UI Is CheckBox Then
               UI.Enabled = False
            ElseIf TypeOf UI Is MaskEdBox Then
               UI.Enabled = True
               If UI.name = MskMachine.name Then
                  If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
                     UI.Text = gConstMachineFormat9
                  Else
                     UI.Text = gConstMachineFormat8
                  End If
                  UI.tag = ""
               End If
            ElseIf TypeOf UI Is CommandButton Then
               If UI.name = cmdSave.name Or UI.name = cmdCancel.name Or UI.name = cmdAddDetail.name Then
                  UI.Enabled = True
               ElseIf UI.name = cmdFind.name Then
                  UI.Enabled = cBoolTag(UI.tag)
               Else
                  UI.Enabled = False
               End If
            ElseIf TypeOf UI Is ComboSelect Then
               UI.Enabled = True
               UI.Text = ""
            End If
         Next
         
         For i = 0 To cmdDate.count - 1
            cmdDate(i).Enabled = True
         Next
         
      Case Enum_ScrMode.Edit
      
         cmdEdit.Enabled = False
         cmdSave.Enabled = True
         cmdCancel.Enabled = True
         cmdAdd.Visible = False
         cmdDelete.Visible = False
         cmdSearch.Visible = False
         cmdPrint.Visible = False
         cmdPrintDetail.Visible = False
         cmdSave.Visible = True
         cmdCancel.Visible = True
         cmdExit.Visible = False
         
         For Each UI In Controls
            If TypeOf UI Is SmartTextBox Then
               If UI.name <> txtUsrCreate.name And UI.name <> txtUsrCreateDate.name And _
                  UI.name <> txtUsrUpdate.name And UI.name <> txtUsrUpdateDate.name And _
                  UI.name <> txtMachineDesc.name Then
                     UI.Locked = False
                     UI.TabStop = True
               Else
                  UI.Locked = True
                  UI.TabStop = False
               End If
               If UI.name = "txtYear" Then
                  UI.Locked = True
               End If
            ElseIf TypeOf UI Is CheckBox Then
               UI.Enabled = True
            ElseIf TypeOf UI Is MaskEdBox Then
               UI.Enabled = True
            ElseIf TypeOf UI Is CommandButton Then
               If UI.name = cmdSave.name Or UI.name = cmdCancel.name Or UI.name = cmdAddDetail.name Or UI.name = cmdRepair.name Then
                  UI.Enabled = True
               ElseIf UI.name = cmdFind.name Then
                  UI.Enabled = cBoolTag(UI.tag)
               Else
                  UI.Enabled = False
               End If
            ElseIf TypeOf UI Is ComboSelect Then
               UI.Enabled = True
            End If
         Next
         
         For i = 0 To cmdDate.count - 1
            cmdDate(i).Enabled = True
         Next
         If bModeDaliy Then cmdAdd.Visible = False
   End Select
   
   Call chkStatus
   
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "bSetUI")
   err.Raise gErrhandler.LastErrNo, "bSetUI", gErrhandler.LastErrMsg

End Function


Private Sub InitGrid1()
On Error GoTo ErrHandle

Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Call Grid_Init_Default(grdEX_Plan, False, True, True)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประจำปี/ระหว่างปี", 4, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 4, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ความสำคัญ", 4, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "หมายเลขเครื่องจักรกล", 7, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "ชื่อเครื่องจักรกล", 8, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "ยี่ห้อ/รุ่น", 8, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สังกัด", 4, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "มิเตอร์", 4, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เกินอายุ", 4, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "10", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "11", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "12", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "1", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "2", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "3", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "4", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "5", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "6", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "7", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "8", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "9", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รวมประมาณราคาซ่อม", 6, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เวลาทำการ", 5, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าจ้างซ่อม", 6, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าอะไหล่", 6, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เหตุผลเพิ่มเติม", 7, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "DOH_ID", 0, jgexAlignCenter, jgexNoButton, , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "MAJOR_ID", 0, jgexAlignCenter, jgexNoButton, , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "FLAG_YEARLY", 0, jgexAlignCenter, jgexNoButton, , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "OWNER_ORG_ID", 0, jgexAlignCenter, jgexNoButton, , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "EXCEED", 0, jgexAlignCenter, jgexNoButton, , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "STATUS", 0, jgexAlignCenter, jgexNoButton, , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "REQ_CREATE_USER", 0, jgexAlignCenter, jgexNoButton, , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "REQ_CREATE_DATETIME", 0, jgexAlignCenter, jgexNoButton, , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "REQ_UPDATE_USER", 0, jgexAlignCenter, jgexNoButton, , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "REQ_UPDATE_DATETIME", 0, jgexAlignCenter, jgexNoButton, , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "APPROVE_DATE", 0, jgexAlignCenter, jgexNoButton, , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "FLAG_OWNER_REPAIR", 0, jgexAlignCenter, jgexNoButton, , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ORG_ID_REPAIR", 0, jgexAlignCenter, jgexNoButton, , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ORG_CODE_SCODE_REPAIR", 0, jgexAlignCenter, jgexNoButton, , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "BUDGET_REPAIR", 0, jgexAlignCenter, jgexNoButton, , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "BUDGET_PART", 0, jgexAlignCenter, jgexNoButton, , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "APP_CREATE_USER", 0, jgexAlignCenter, jgexNoButton, , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "APP_CREATE_DATETIME", 0, jgexAlignCenter, jgexNoButton, , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "AMOUNT", 0, jgexAlignCenter, jgexNoButton, , False) ' วงเงินซ่อมปรับปรุงสภาพ

m_TotalWidth = 40


Call CrateGrid(grdEX_Plan, m_GXColumns, m_TotalWidth)

Set mCGridEx_Plan = New CGridEX
Set mCArray_Plan = New CGrdArray
Set mCArray_Plan_REPORT = New CGrdArray
Call mCArray_Plan.init(CONST_COL_COUNT)
Call mCArray_Plan_REPORT.init(CONST_COL_COUNT)
Call mCGridEx_Plan.InitObject(grdEX_Plan, mCArray_Plan, , False)
mCGridEx_Plan.AutoSortColumn = False
mCGridEx_Plan.NotColumnResize = True

'Dim i As Integer
'Dim j As Integer
'Dim colNew As JSColumn
'
'   Set colNew = grdEX_Plan.Columns.Add("ประจำปี/ระหว่างปี", jgexText, , "") 'ประจำปี/ระหว่างปี
'   colNew.Width = 1000
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'   Set colNew = grdEX_Plan.Columns.Add("สถานะ", jgexText, , "") 'สถานะ
'   colNew.Width = 1000
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'   Set colNew = grdEX_Plan.Columns.Add("ความสำคัญ", jgexText, , "") 'ความสำคัญ
'   colNew.Width = 1000
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'   Set colNew = grdEX_Plan.Columns.Add("หมายเลขเครื่องจักรกล", jgexText, , "") 'หมายเลขเครื่องจักรกล
'   colNew.Width = 1500
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'   Set colNew = grdEX_Plan.Columns.Add("ยี่ห้อ", jgexText, , "") 'ยี่ห้อ
'   colNew.Width = 1500
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'   Set colNew = grdEX_Plan.Columns.Add("สังกัด", jgexText, , "") 'สังกัด
'   colNew.Width = 600
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'   Set colNew = grdEX_Plan.Columns.Add("มิเตอร์", jgexText, , "") 'มิเตอร์
'   colNew.Width = 600
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'   Set colNew = grdEX_Plan.Columns.Add("เกินอายุ", jgexText, , "") 'เกินอายุ
'   colNew.Width = 650
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'   Set colNew = grdEX_Plan.Columns.Add("10", jgexText, , "")  '10
'   colNew.Width = 230
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'   Set colNew = grdEX_Plan.Columns.Add("11", jgexText, , "") '11
'   colNew.Width = 230
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'   Set colNew = grdEX_Plan.Columns.Add("12", jgexText, , "") '10
'   colNew.Width = 230
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'   Set colNew = grdEX_Plan.Columns.Add("1", jgexText, , "") '10
'   colNew.Width = 230
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'   Set colNew = grdEX_Plan.Columns.Add("2", jgexText, , "") '10
'   colNew.Width = 230
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'   Set colNew = grdEX_Plan.Columns.Add("3", jgexText, , "") '10
'   colNew.Width = 230
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'   Set colNew = grdEX_Plan.Columns.Add("4", jgexText, , "") '10
'   colNew.Width = 230
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'   Set colNew = grdEX_Plan.Columns.Add("5", jgexText, , "") '10
'   colNew.Width = 230
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'   Set colNew = grdEX_Plan.Columns.Add("6", jgexText, , "") '10
'   colNew.Width = 230
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'   Set colNew = grdEX_Plan.Columns.Add("7", jgexText, , "") '10
'   colNew.Width = 230
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'   Set colNew = grdEX_Plan.Columns.Add("8", jgexText, , "") '10
'   colNew.Width = 230
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'   Set colNew = grdEX_Plan.Columns.Add("9", jgexText, , "") '10
'   colNew.Width = 230
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'   Set colNew = grdEX_Plan.Columns.Add("เวลาทำการ", jgexText, , "") 'เวลาทำการ
'   colNew.Width = 900
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'   Set colNew = grdEX_Plan.Columns.Add("ค่าจ้างซ่อม", jgexText, , "") 'ค่าจ้างซ่อม
'   colNew.Width = 1500
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'   Set colNew = grdEX_Plan.Columns.Add("ค่าอะไหล่", jgexText, , "") 'ค่าอะไหล่
'   colNew.Width = 1500
'   colNew.HeaderAlignment = jgexAlignCenter: colNew.TextAlignment = jgexAlignCenter
'
'    mRowCount = 2
'
'    ReDim mavarData(1 To 23, 1 To mRowCount)
'    For i = 9 To 20
'         For j = 1 To 2
'            mavarData(i, j) = "X"
'         Next j
'    Next i
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid1")
   err.Raise gErrhandler.LastErrNo, "InitGrid1", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid2()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Call Grid_Init_Default(grdEX_Plan_D, False, True, True)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ระบบ", 3, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ซ่อม", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "EQ_SYSTEM_ID", 0, jgexAlignCenter, jgexNoButton, , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "MAJOR_ID", 0, jgexAlignCenter, jgexNoButton, , False)
m_TotalWidth = 5

Call CrateGrid(grdEX_Plan_D, m_GXColumns, m_TotalWidth)

Set mCGridEx_Plan_D = New CGridEX
Set mCArray_Plan_D = New CGrdArray
Set mCArray_Plan_D_REPORT = New CGrdArray
Call mCArray_Plan_D_REPORT.init(CONST_COL_COUNT_D)
Call mCArray_Plan_D.init(CONST_COL_COUNT_D)
Call mCGridEx_Plan_D.InitObject(grdEX_Plan_D, mCArray_Plan_D, , False)
mCGridEx_Plan_D.AutoSortColumn = False
mCGridEx_Plan_D.NotColumnResize = False
grdEX_Plan_D.ColumnAutoResize = True
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid2")
   err.Raise gErrhandler.LastErrNo, "InitGrid2", gErrhandler.LastErrMsg
End Sub


Private Sub FillData()
On Error GoTo ErrHandle
Dim sMachine As String, sMachineID As String
Dim sMajor_ID As String

If mCArray_Plan.ItemCount > 0 Then

   Call Show_Amount(Trim$(mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_AMOUNT)))
   txtPriority.Text = Trim$(mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_EQ_ORDER))
   sMachine = Trim$(mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_DOH_NO))
   sMachineID = Trim$(mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_DOH_ID))
   If Trim$(sMachine) <> "" Then
      MskMachine.Text = sMachine
      MskMachine.tag = sMachineID
   Else
      If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
         MskMachine.Text = gConstMachineFormat9
      Else ' นอกเงินทุน
         MskMachine.Text = gConstMachineFormat8
      End If
   End If
   txtMachineDesc.Text = Trim$(mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_DOH_NAME))
   txtEffort.Text = mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_EFFORT)
   txtEst_Repair_Expense.Text = Format_Number(mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_EST_REPAIR_EXPENSE), 2, True)
   txtEst_Part_Expense.Text = Format_Number(mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_EST_PART_EXPENSE), 2, True)
   txtReMark_Req.Text = Trim$(mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_REMARK_REQ))
   txtMeter.Text = Format_Number(mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_METER), 0, False)
   If Trim$(mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_MONTH1)) = gConstREPAIR_VALUE Then Check1.value = CHK_TRUE Else Check1.value = CHK_FALSE
   If Trim$(mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_MONTH2)) = gConstREPAIR_VALUE Then Check2.value = CHK_TRUE Else Check2.value = CHK_FALSE
   If Trim$(mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_MONTH3)) = gConstREPAIR_VALUE Then Check3.value = CHK_TRUE Else Check3.value = CHK_FALSE
   If Trim$(mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_MONTH4)) = gConstREPAIR_VALUE Then Check4.value = CHK_TRUE Else Check4.value = CHK_FALSE
   If Trim$(mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_MONTH5)) = gConstREPAIR_VALUE Then Check5.value = CHK_TRUE Else Check5.value = CHK_FALSE
   If Trim$(mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_MONTH6)) = gConstREPAIR_VALUE Then Check6.value = CHK_TRUE Else Check6.value = CHK_FALSE
   If Trim$(mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_MONTH7)) = gConstREPAIR_VALUE Then Check7.value = CHK_TRUE Else Check7.value = CHK_FALSE
   If Trim$(mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_MONTH8)) = gConstREPAIR_VALUE Then Check8.value = CHK_TRUE Else Check8.value = CHK_FALSE
   If Trim$(mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_MONTH9)) = gConstREPAIR_VALUE Then Check9.value = CHK_TRUE Else Check9.value = CHK_FALSE
   If Trim$(mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_MONTH10)) = gConstREPAIR_VALUE Then Check10.value = CHK_TRUE Else Check10.value = CHK_FALSE
   If Trim$(mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_MONTH11)) = gConstREPAIR_VALUE Then Check11.value = CHK_TRUE Else Check11.value = CHK_FALSE
   If Trim$(mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_MONTH12)) = gConstREPAIR_VALUE Then Check12.value = CHK_TRUE Else Check12.value = CHK_FALSE
   
   txtUsrCreate.Text = Trim$(mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_REQ_CREATE_USER))
   txtUsrCreateDate.Text = Trim$(mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_REQ_CREATE_DATETIME))
   txtUsrUpdate.Text = Trim$(mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_REQ_UPDATE_USER))
   txtUsrUpdateDate.Text = Trim$(mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_REQ_UPDATE_DATETIME))
   
   ' ที่มีปุ่ม "เพิ่มรายการ" ขึ้นมาก่อนกด "แก้ไข" แก้ตรงนี้นะ Initial -> Ready
   If mScreenMasterMode.Mode = Ready Then
       Call Lock_ForEdit(False, False, False, False, False, False)
       sMajor_ID = Trim$(mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_MAJOR_ID))
       Call Make_Action_Plan_D(sMajor_ID)
   Else
      If bModeDaliy Then ' ประจำปี
      
         If Trim$(mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_STATUS)) <> gMajorStatus.MAJOR_STATUS_WAIT_CODE Then
            Call Lock_ForEdit(False, True, False, False, False, False)
         Else
            Call Lock_ForEdit(True, True, True, True, False, True)
         End If
         
      Else  'ระหว่างปี
      
         If Trim$(mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_FLAG_YEARLY)) = FLAG_Y Then  'ถ้าเป็นประจำปีไม่ให้แก้ไข
            Call Lock_ForEdit(False, True, False, False, False, False)
            
         Else
            If Trim$(mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_STATUS)) <> gMajorStatus.MAJOR_STATUS_WAIT_CODE Then
               Call Lock_ForEdit(False, True, False, False, False, False)
            Else
               Call Lock_ForEdit(True, True, True, True, False, True)
            End If
         End If
            
      End If
      sMajor_ID = Trim$(mCArray_Plan.data(grdEX_Plan.RowIndex(grdEX_Plan.row), CONST_MAJOR_ID))
      Call Make_Action_Plan_D(sMajor_ID)
      
   End If
   
Else

     Call ClearData_Detail
     If mScreenMasterMode.Mode <> Initial Then
         Call Lock_ForEdit(False, True, False, False, False, False)
     Else
         Call Lock_ForEdit(False, False, False, False, False, False)
     End If

End If

Call SumPrice_Est
Call chkStatus
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData")
   err.Raise gErrhandler.LastErrNo, "FillData", gErrhandler.LastErrMsg
End Sub

Private Sub Show_Amount(ByVal sAmount As String)
On Error GoTo ErrHandle

lblAmount.Caption = "ซ่อมปรับปรุงสภาพ : " & Format_Number(sAmount, 2, True) & " บาท"
If Len(sAmount) = 0 Then
   RepairBudgetAmount = 0
ElseIf Not IsNumeric(sAmount) Then
   RepairBudgetAmount = 0
Else
   RepairBudgetAmount = CDbl(sAmount)
End If


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Show_Amount")
   err.Raise gErrhandler.LastErrNo, "Show_Amount", gErrhandler.LastErrMsg
End Sub

Private Sub Make_Action_Plan_D(ByVal sMajor_ID As String)
On Error GoTo ErrHandle

   mCArray_Plan_D.Clear
   mCGridEx_Plan_D.Rebind
   Call mClsPlan_D.ActionData(sMajor_ID, mCArray_Plan_D)
   mCGridEx_Plan_D.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Make_Action_Plan_D")
   err.Raise gErrhandler.LastErrNo, "Make_Action_Plan_D", gErrhandler.LastErrMsg
End Sub

Private Sub Lock_ForEdit(blnLock As Boolean, ByVal EnabledCmdAdd As Boolean, ByVal EnabledCmdEdit As Boolean, ByVal EnabledCmdDelete As Boolean, Optional ByVal EnabledMachine As Boolean = False, Optional ByVal EnabledRepair As Boolean = False)
On Error GoTo ErrHandle

cmdAddDetail.Enabled = EnabledCmdAdd
cmdDeleteDetail.Enabled = EnabledCmdEdit
cmdEditDetail.Enabled = EnabledCmdDelete
cmdRepair.Enabled = EnabledRepair
If Not blnLock Then
   txtPriority.Locked = True: txtPriority.TabStop = False
   txtMeter.Locked = True: txtMeter.TabStop = False
   txtEffort.Locked = True: txtEffort.TabStop = False
   txtEst_Repair_Expense.Locked = True: txtEst_Repair_Expense.TabStop = False
   txtEst_Part_Expense.Locked = True: txtEst_Part_Expense.TabStop = False
   txtReMark_Req.Locked = True: txtReMark_Req.TabStop = False
   MskMachine.Enabled = False
   cmdFind.Enabled = False
   fraCheck.Enabled = False
   Check1.Enabled = False: Check2.Enabled = False
   Check3.Enabled = False: Check4.Enabled = False
   Check4.Enabled = False: Check5.Enabled = False
   Check6.Enabled = False: Check7.Enabled = False
   Check8.Enabled = False: Check9.Enabled = False
   Check10.Enabled = False: Check11.Enabled = False
   Check12.Enabled = False
Else
   txtPriority.Locked = False: txtPriority.TabStop = True
   txtMeter.Locked = False: txtMeter.TabStop = True
   txtEffort.Locked = False: txtEffort.TabStop = True
   txtEst_Repair_Expense.Locked = False: txtEst_Repair_Expense.TabStop = True
   txtEst_Part_Expense.Locked = False: txtEst_Part_Expense.TabStop = True
   txtReMark_Req.Locked = False: txtReMark_Req.TabStop = True
   fraCheck.Enabled = True
   If EnabledMachine Then
      MskMachine.Enabled = True
      cmdFind.Enabled = cBoolTag(cmdFind.tag)
   Else
      MskMachine.Enabled = False
      cmdFind.Enabled = False
   End If
   Check1.Enabled = True: Check2.Enabled = True
   Check3.Enabled = True: Check4.Enabled = True
   Check4.Enabled = True: Check5.Enabled = True
   Check6.Enabled = True: Check7.Enabled = True
   Check8.Enabled = True: Check9.Enabled = True
   Check10.Enabled = True: Check11.Enabled = True
   Check12.Enabled = True
   
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Lock_ForEdit")
   err.Raise gErrhandler.LastErrNo, "Lock_ForEdit", gErrhandler.LastErrMsg
End Sub

Private Sub ClearData_Detail()
On Error GoTo ErrHandle

   
   txtPriority.Text = ""
   
   MskMachine.Text = ClearMskEd(MskMachine)
   
   MskMachine.tag = ""
   txtMachineDesc.Text = ""
   txtEffort.Text = ""
   txtEst_Repair_Expense.Text = ""
   txtEst_Part_Expense.Text = ""
   txtMeter.Text = ""
   txtReMark_Req.Text = ""
   Check1.value = CHK_FALSE
   Check2.value = CHK_FALSE
   Check3.value = CHK_FALSE
   Check4.value = CHK_FALSE
   Check5.value = CHK_FALSE
   Check6.value = CHK_FALSE
   Check7.value = CHK_FALSE
   Check8.value = CHK_FALSE
   Check9.value = CHK_FALSE
   Check10.value = CHK_FALSE
   Check11.value = CHK_FALSE
   Check12.value = CHK_FALSE
   Call Show_Amount("0.00")

   If mCArray_Plan_D.ItemCount > 0 Then
      mCArray_Plan_D.Clear
      mCGridEx_Plan_D.Rebind
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearData_Detail")
   err.Raise gErrhandler.LastErrNo, "ClearData_Detail", gErrhandler.LastErrMsg
End Sub
Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
  Dim sBugetYear As String
  Dim mblnAllOrg As Boolean
  Dim errcode As Long
  If bModeDaliy Then
 
      If Trim$(txtYear.Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtYear.Enabled Then txtYear.SetFocus
         GoTo BEFORE_EXIT
      End If
      If Len(txtYear.Text) <> 4 Then
         Call GetResMsg(0, GetMsg(Duplicate_Data, "ปีงบประมาณ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtYear.Enabled Then txtYear.SetFocus
         GoTo BEFORE_EXIT
      End If
      
      FlagInsertBetweenYear = False
      If Not Chk_Org(mblnAllOrg) Then
         Call MsgBox("หน่วยงานนี้ไม่สามารถสร้างแผนซ่อมปรับปรุงสภาพได้", vbInformation, MSG_TITLE_INFORMATION)
         GoTo BEFORE_EXIT
      End If
      
      If Not bModeDaliy Then
         If MsgBox("ต้องการสร้างแผนซ่อมปรับปรุงสภาพใช่หรือไม่", vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
            mScreenMasterMode.Mode = Initial
            Call bSetUI(mScreenMasterMode.Mode)
            lblOrg_Code.Caption = gUser.Org_Code & "-" & gUser.Org_SubCode & " : " & gUser.ORG_NAME
            Call SetOrg_Tag(gUser.ORG_ID, gUser.Org_Center)
            GoTo BEFORE_EXIT
         End If
      End If
      sBugetYear = Trim$(txtYear.Text)
      If Not GetSetPeriod(sBugetYear, "1") Then GoTo BEFORE_EXIT
      lblYear.Caption = sBugetYear
      mScreenMasterMode.Mode = Add
      mScreenDetailMode.Mode = Initial
      Call bSetUI(mScreenMasterMode.Mode)
      mCArray_Plan.Clear
      mCArray_Plan_D.Clear
      mCGridEx_Plan.Rebind
      mCGridEx_Plan_D.Rebind
      If Not mClsPlan_D Is Nothing Then Set mClsPlan_D = Nothing
      Set mClsPlan_D = New clsPlan
      lblOrg_Code.Caption = gUser.Org_Code & "-" & gUser.Org_SubCode & " : " & gUser.ORG_NAME
      Call SetOrg_Tag(gUser.ORG_ID, gUser.Org_Center)
      Call FillData
      Call GetRecentOfficer
      'txtYear.Text = sBugetYear
   Else
      FlagInsertBetweenYear = True
      If Not CheckYear Then GoTo BEFORE_EXIT
      mScreenMasterMode.Mode = Add
      mScreenDetailMode.Mode = Initial
      Call bSetUI(mScreenMasterMode.Mode)
      If Not LoadData_Plan(errcode, "Y", lYear, gUser.ORG_ID) Then GoTo BEFORE_EXIT
'      Call Chk_Enable_Master(ErrCode)
      If grdEX_Plan.ItemCount > 0 Then grdEX_Plan.row = 1
      Call FillData
      If errcode <> ERR_CODE_NO_DATA Then
         txtYear.Text = lYear
         txtSeqeunce.Text = lMax_Peraid
         lblYear.Caption = lYear
         mLock.UnlockUI
      End If
'      If Not GetSetPeriod(sYear, "1") Then GoTo BEFORE_EXIT
'      txtYear.Text = sYear
'      mScreenMasterMode.Mode = Add
'      mScreenDetailMode.Mode = Initial
'      Call bSetUI(mScreenMasterMode.Mode)
'      mCArray_Plan.Clear
'      mCArray_Plan_D.Clear
'      mCGridEx_Plan.Rebind
'      mCGridEx_Plan_D.Rebind
'      If Not mClsPlan_D Is Nothing Then Set mClsPlan_D = Nothing
'      Set mClsPlan_D = New clsPlan
'      lblOrg_Code.Caption = gUser.Org_Code & "-" & gUser.Org_SubCode & " : " & gUser.ORG_NAME
'      Call SetOrg_Tag(gUser.ORG_ID, gUser.Org_Center)
'      Call FillData
'      Call GetRecentOfficer
   End If
   mScreenMasterMode.Mode = Add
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
Private Function ApprPlanRepair(SERVICE_OPTION As String) As Boolean
On Error GoTo ErrHandle
ApprPlanRepair = False
Dim pSASD As Long
Dim rcode As Long

   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", SERVICE_OPTION) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "PLAN_MAJOR_ID", Trim$(lblYear.tag)) Then GoTo BEFORE_EXIT
  
   If Not modUtil.CallService(gSASc, "E5_ApprPlanRepair", pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSASc, rcode) Then GoTo BEFORE_EXIT
   
ApprPlanRepair = True
BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "ApprPlanRepair")
   err.Raise gErrhandler.LastErrNo, "ApprPlanRepair", gErrhandler.LastErrMsg
End Function
Private Function GetRecentOfficer() As Boolean
On Error GoTo ErrHandle

Dim pSASD As Long
Dim rcode As Long, lngInstr As Long
Dim sData As String

GetRecentOfficer = False

pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT

If Not modUtil.CallService(gSASc, "E5_GetRecentPlanRepair", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
'If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT

cboReport_Name.Text = SASDGetValue(gSASc, rcode, "REPORT_NAME")
txtReport_Pos.Text = SASDGetValue(gSASc, rcode, "REPORT_POS")

cboPS_Name.Text = SASDGetValue(gSASc, rcode, "PS_NAME")
txtPS_Pos.Text = SASDGetValue(gSASc, rcode, "PS_POS")

GetRecentOfficer = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetRecentOfficer")
   err.Raise gErrhandler.LastErrNo, "GetMachine_No", gErrhandler.LastErrMsg
End Function

Private Function GetSetPeriod(ByRef sBugetYear As String, ByVal sServiceOpt As String, Optional ByVal blnDelete As Boolean = False) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pData(2) As String
Dim sMsgThai As String
Dim mServiceName As String
GetSetPeriod = False


pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", sServiceOpt) Then GoTo BEFORE_EXIT

If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", Trim$(txtYear.Text)) Then GoTo BEFORE_EXIT

mServiceName = "E5_GetSetPeriod"
If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
   GoTo BEFORE_EXIT
End If

If rcode <= 0 Then
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSASc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Or val(sData) = RET_DUPLICATE_DATA Then
   If Not blnDelete Then
      sMsgThai = gSASc.SASDGetValue(rcode, RET_MSG_TH)
   Else
      sMsgThai = "ไม่สามารถลบแผนได้เนื่องจาก ไม่อยู่ในช่วงเวลาบันทึกแผนซ่อมปรับปรุงสภาพ"
   End If
   Call GetResMsg(0, sMsgThai, , vbInformation, MSG_TITLE_INFORMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSASc.SASDGetValue(rcode, RET_MSG)
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

sBugetYear = gSASc.SASDGetValue(rcode, "BUDGET_YEAR")

GetSetPeriod = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetSetPeriod")
   err.Raise gErrhandler.LastErrNo, "GetSetPeriod", gErrhandler.LastErrMsg
End Function

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim sYear As String, sOrg_ID As String, sOrg_Code As String
Dim sOrg_Center As String
Dim mFlagYearly As String
Dim errcode As Long
Dim blnEdit As Boolean
Dim sMajor_ID As String

sYear = Trim$(lblYear.Caption)
Call SplitOrg_Tag(sOrg_ID, sOrg_Center)
sOrg_Code = Trim$(lblOrg_Code.Caption)
If mScreenMasterMode.Mode = Edit Then blnEdit = True Else blnEdit = False
mScreenMasterMode.Mode = Initial
Call bSetUI(mScreenMasterMode.Mode)
Call Case_AddData(False)
Call mCArray_Plan.Clear
Call mCArray_Plan_D.Clear
mCGridEx_Plan.Rebind
mCGridEx_Plan_D.Rebind
If blnEdit Then
   lblYear.Caption = sYear
   Call SetOrg_Tag(sOrg_ID, sOrg_Center)
   lblOrg_Code.Caption = sOrg_Code
   If bModeDaliy Then  ' ประจำปี
      mFlagYearly = "Y"
   Else
      mFlagYearly = "A"
   End If
   If Not LoadData_Plan(errcode, mFlagYearly, sYear, sOrg_ID) Then GoTo BEFORE_EXIT
   Call Chk_Enable_Master(errcode)
   If grdEX_Plan.ItemCount > 0 Then grdEX_Plan.row = 1
   Call FillData
   If errcode <> ERR_CODE_NO_DATA Then
      mLock.UnlockUI
'      If grdEX_Plan.enabled Then grdEX_Plan.SetFocus
   End If
   
Else
   lblYear.Caption = ""
   lblYear.tag = ""
   Call SetOrg_Tag(sOrg_ID, sOrg_Center)
   lblOrg_Code.Caption = sOrg_Code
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

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim sBugetYear As String
   If bModeDaliy Then
      If Not GetSetPeriod(sBugetYear, "2") Then GoTo BEFORE_EXIT
   End If
   mScreenMasterMode.Mode = Edit
   mScreenDetailMode.Mode = Initial
   Call bSetUI(mScreenMasterMode.Mode)
   Call FillData
   mLock.UnlockUI
'   If grdEX_Plan.enabled Then grdEX_Plan.SetFocus
   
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

Private Sub LoadClass_Plan_D(ByRef mSASc As SASc5CLI.SASc_5, ByVal rcode As Long)
On Error GoTo ErrHandle
Dim sData As String
Dim rowCount As Long, i As Long
ReDim pData(CONST_COL_COUNT_D - 1) As String

sData = gSASc.SASDGetValue(rcode, "ROW_COUNT_D")
rowCount = val(sData)

For i = 0 To rowCount - 1

   pData(CONST_EQ_SYSTEM_CODE_D) = SASDGetValue_Array(mSASc, rcode, "EQ_SYSTEM_CODE_D", i)
   pData(CONST_REPAIR_D) = gConstREPAIR_VALUE
   pData(CONST_EQ_SYSTEM_ID_D) = SASDGetValue_Array(mSASc, rcode, "EQ_SYSTEM_ID_D", i)
   pData(CONST_MAJOR_ID_D) = SASDGetValue_Array(mSASc, rcode, "MAJOR_ID_D", i)
   mClsPlan_D.AddData pData
   
Next

BEFORE_EXIT:

   Exit Sub
ErrHandle:

   Call gErrhandler.LogError(MODULE_NAME, "LoadClass_Plan_D")
   err.Raise gErrhandler.LastErrNo, "LoadClass_Plan_D", gErrhandler.LastErrMsg
End Sub

Private Sub LoadClass_Plan_D_REPORT(ByRef mSASc As SASc5CLI.SASc_5, ByVal rcode As Long)
On Error GoTo ErrHandle
Dim sData As String
Dim rowCount As Long, i As Long
ReDim pData(CONST_COL_COUNT_D - 1) As String

sData = gSASc.SASDGetValue(rcode, "ROW_COUNT_D")
rowCount = val(sData)

For i = 0 To rowCount - 1

   pData(CONST_EQ_SYSTEM_CODE_D) = SASDGetValue_Array(mSASc, rcode, "EQ_SYSTEM_CODE_D", i)
   pData(CONST_REPAIR_D) = gConstREPAIR_VALUE
   pData(CONST_EQ_SYSTEM_ID_D) = SASDGetValue_Array(mSASc, rcode, "EQ_SYSTEM_ID_D", i)
   pData(CONST_MAJOR_ID_D) = SASDGetValue_Array(mSASc, rcode, "MAJOR_ID_D", i)
   mClsPlan_D_REPORT.AddData pData
   
Next

BEFORE_EXIT:

   Exit Sub
ErrHandle:

   Call gErrhandler.LogError(MODULE_NAME, "LoadClass_Plan_D_REPORT")
   err.Raise gErrhandler.LastErrNo, "LoadClass_Plan_D_REPORT", gErrhandler.LastErrMsg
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

Private Function Validate_Master() As Boolean
On Error GoTo ErrHandle
Validate_Master = False
Dim i As Long, k As Long
Dim sMajor_ID As String, sMsgBox As String
Dim mArrayActionSys As CGrdArray


   Dim cls As clsValidateCboOfficer
   Set cls = New clsValidateCboOfficer

   'Validate Officer
   Call cls.AddCombo(cboReport_Name)
   Call cls.AddCombo(cboPS_Name)
   
   If Not cls.Validate Then
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date_MaskEd(mskDate(0), lblReport_Date.Caption, False) Then
      mLock.UnlockUI
      stbMainMenu.Selected(0) = False
      stbMainMenu.Selected(1) = True
      If mskDate(0).Enabled Then mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date_MaskEd(mskDate(1), lblPS_Date.Caption, False) Then
      mLock.UnlockUI
      stbMainMenu.Selected(0) = False
      stbMainMenu.Selected(1) = True
      If mskDate(1).Enabled Then mskDate(1).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboReport_Name.Text <> "" Then
      If Trim$(txtReport_Pos.Text) = "" Or mskDate(0).Text = gConstMskDate Then
         Call GetResMsg(0, GetMsg(Missing_Data, "ผู้ทำรายงานให้สมบูรณ์", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         stbMainMenu.Selected(0) = False
         stbMainMenu.Selected(1) = True
         If mskDate(0).Enabled Then mskDate(0).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If cboPS_Name.Text <> "" Then
      If Trim$(txtPS_Pos.Text) = "" Or mskDate(1).Text = gConstMskDate Then
         Call GetResMsg(0, GetMsg(Missing_Data, "PS ให้สมบูรณ์", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         stbMainMenu.Selected(0) = False
         stbMainMenu.Selected(1) = True
         If mskDate(1).Enabled Then mskDate(1).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

Set mArrayActionSys = New CGrdArray
Call mArrayActionSys.init(CONST_COL_COUNT_D)

If mCArray_Plan.ItemCount < 1 Then
   Call GetResMsg(0, GetMsg(Require_Data_InGrid, "เครื่องจักรกล"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   stbMainMenu.Selected(0) = True
   If grdEX_Plan.Enabled Then grdEX_Plan.SetFocus
   GoTo BEFORE_EXIT
End If

If bModeDaliy Then 'ประจำปี
   'If Not Check_Machine_Daily Then GoTo BEFORE_EXIT
Else 'ระหว่างปี
  ' If Not Check_Machine_Between Then GoTo BEFORE_EXIT
End If


For i = 1 To mCArray_Plan.ItemCount
  If Trim$(mCArray_Plan.data(i, CONST_STATUS)) = gMajorStatus.MAJOR_STATUS_WAIT_CODE Then
      mArrayActionSys.Clear
      sMajor_ID = Trim$(mCArray_Plan.data(i, CONST_MAJOR_ID))
      Call mClsPlan_D.ActionData(sMajor_ID, mArrayActionSys)
      If mArrayActionSys.ItemCount < 1 Then
         sMsgBox = "หมายเลขเครื่องจักรกล " & Trim$(mCArray_Plan.data(i, CONST_DOH_NO))
         sMsgBox = sMsgBox & " ยังไม่ได้ระบุระบบที่ซ่อม"
         Call GetResMsg(0, sMsgBox, , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         stbMainMenu.Selected(0) = True
         grdEX_Plan.row = i
         If grdEX_Plan.Enabled Then grdEX_Plan.SetFocus
         GoTo BEFORE_EXIT
      End If
  End If
Next

Validate_Master = True

BEFORE_EXIT:
   If Not mArrayActionSys Is Nothing Then Set mArrayActionSys = Nothing
   Exit Function
ErrHandle:
   If Not mArrayActionSys Is Nothing Then Set mArrayActionSys = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Master")
   err.Raise gErrhandler.LastErrNo, "Validate_Master", gErrhandler.LastErrMsg
End Function

Private Function Check_Machine_Daily() As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim sMsgBox As String

Check_Machine_Daily = False

For i = 1 To mCArray_Plan.ItemCount
  If Trim$(mCArray_Plan.data(i, CONST_STATUS)) = gMajorStatus.MAJOR_STATUS_WAIT_CODE Then
     Check_Machine_Daily = True
     GoTo BEFORE_EXIT
  End If
Next

sMsgBox = "ข้อมูลไม่ถูกต้องเนื่องจากเครื่องจักรกลประจำปี" & vbNewLine & "ทั้งหมดไม่อยู่ในสถานะรออนุมัติ"
Call GetResMsg(0, sMsgBox, , vbExclamation, MSG_TITLE_EXCLAMATION)
mLock.UnlockUI
If grdEX_Plan.Enabled Then grdEX_Plan.SetFocus

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Check_Machine_Daily")
   err.Raise gErrhandler.LastErrNo, "Check_Machine_Daily", gErrhandler.LastErrMsg
End Function

Private Function Check_Machine_Between() As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim sMsgBox As String
Dim blnFlagDaliy As Boolean  ' check ว่าเครื่องจักรกลเป้นประจำปีทั้งหมดหรือเปล่า
blnFlagDaliy = True
Check_Machine_Between = False


For i = 1 To mCArray_Plan.ItemCount
  If Trim$(mCArray_Plan.data(i, CONST_FLAG_YEARLY)) = FLAG_N Then
      blnFlagDaliy = False
      If Trim$(mCArray_Plan.data(i, CONST_STATUS)) = gMajorStatus.MAJOR_STATUS_WAIT_CODE Then
         Check_Machine_Between = True
         GoTo BEFORE_EXIT
      End If
  End If
Next

If blnFlagDaliy Then ' มีเฉพาะเครื่องจักรกลประจำปี
   sMsgBox = "ข้อมูลไม่ถูกต้องเนื่องจากเครื่องจักรกลทั้งหมดเป็นประจำปี"
Else
   sMsgBox = "ข้อมูลไม่ถูกต้องเนื่องจากเครื่องจักรกลระหว่างปี" & vbNewLine & "ทั้งหมดไม่อยู่ในสถานะรออนุมัติ"
End If
Call GetResMsg(0, sMsgBox, , vbExclamation, MSG_TITLE_EXCLAMATION)
mLock.UnlockUI
If grdEX_Plan.Enabled Then grdEX_Plan.SetFocus

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Check_Machine_Between")
   err.Raise gErrhandler.LastErrNo, "Check_Machine_Between", gErrhandler.LastErrMsg
End Function

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Dim sYear As String, sOrg_ID As String, sOrg_Code As String
Dim sOrg_Center As String
Dim mFlagYearly As String
Dim errcode As Long
Dim blnEdit As Boolean
Dim sMajor_ID As String
   
   If Not Validate_Master Then GoTo BEFORE_EXIT
   If mScreenMasterMode.Mode = Add Then
      If FlagInsertBetweenYear Then
         If Not Insert_ToDBPlanRepairBetweenYear Then GoTo BEFORE_EXIT
      Else
         If Not Insert_ToDB Then GoTo BEFORE_EXIT
      End If
   Else
      If Not Update_ToDB Then GoTo BEFORE_EXIT
   End If
   
   sYear = Trim$(lblYear.Caption)
   Call SplitOrg_Tag(sOrg_ID, sOrg_Center)
   sOrg_Code = Trim$(lblOrg_Code.Caption)
   mScreenMasterMode.Mode = Initial
   Call bSetUI(mScreenMasterMode.Mode)
   Call mCArray_Plan.Clear
   Call mCArray_Plan_D.Clear
   mCGridEx_Plan.Rebind
   mCGridEx_Plan_D.Rebind
   Call Case_AddData(False)
   lblYear.Caption = sYear
   Call SetOrg_Tag(sOrg_ID, sOrg_Center)
   lblOrg_Code.Caption = sOrg_Code
   If bModeDaliy Then  ' ประจำปี
      mFlagYearly = "Y"
   Else
      mFlagYearly = "A"
   End If
   If Not LoadData_Plan(errcode, mFlagYearly, sYear, sOrg_ID) Then GoTo BEFORE_EXIT
   Call Chk_Enable_Master(errcode)
   If grdEX_Plan.ItemCount > 0 Then grdEX_Plan.row = 1
   Call FillData
   If errcode <> ERR_CODE_NO_DATA Then
      mLock.UnlockUI
   '   If grdEX_Plan.enabled Then grdEX_Plan.SetFocus
   End If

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

Private Sub Form_Load()
On Error GoTo ErrHandle

Set mLock = New clsLockUI
Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If bModeDaliy Then
      mScreenNo = SCREENNO(MODULE_NAME) & "-" & gCurrBudgetEquipType
   Else
      mScreenNo = SCREENNO(MODULE_NAME2) & "-" & gCurrBudgetEquipType
   End If
   Call SetModeDaliy
   
   Me.tag = mScreenNo
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdPrint.tag = "PRINT"
   cmdSend.tag = "SEND_PLAN"
   cmdCancelSend.tag = "RETURN_PLAN"
   cmdPrintDetail.tag = "PRINT-DETAIL"

   Call InitForm_Style(Me, True, True, True)
   
   Call Set_TabMenu
   stbMainMenu.ShowMenu
   stbMainMenu.Selected(0) = True
   FrameTab(1).Visible = False
   
   Dim i As Integer
   For i = 0 To cmdDate.count - 1
      cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
   Next
   
   Call LoadDataOfficer
   
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
      MskMachine.Mask = gConstMachineMask9
   Else ' นอกเงินทุน
      MskMachine.Mask = gConstMachineMask8
   End If
   mScreenMasterMode.Mode = Initial
   Set mClsPlan_D = New clsPlan
   Set mClsPlan_D_REPORT = New clsPlan
   Call bSetUI(mScreenMasterMode.Mode)
   Call InitGrid1
   Call InitGrid2
   Call SETUI
   If Not mClsPlan_D Is Nothing Then Set mClsPlan_D = Nothing
   Set mClsPlan_D = New clsPlan
   If Not mClsPlan_D_REPORT Is Nothing Then Set mClsPlan_D_REPORT = Nothing
   Set mClsPlan_D_REPORT = New clsPlan
   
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

Private Sub SETUI()
On Error GoTo ErrHandle

   lblOrg_Code.Caption = gUser.Org_Code & "-" & gUser.Org_SubCode & " : " & gUser.ORG_NAME
   Call SetOrg_Tag(gUser.ORG_ID, gUser.Org_Center)
   grdEX_Plan.Columns(1).Visible = Not bModeDaliy
   grdEX_Plan.Columns(2).Visible = Not bModeDaliy
   'lblPriority.Visible = bModeDaliy
   'txtPriority.Visible = bModeDaliy
   'If Not bModeDaliy Then
  '    lbl1.Left = Label2.Left + 50
  '    MskMachine.Left = lbl1.Left + 1600
  '    cmdFind.Left = MskMachine.Left + 1300
  '    txtMachineDesc.Left = cmdFind.Left + 400
  ' End If
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SETUI")
   err.Raise gErrhandler.LastErrNo, "SETUI", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
If Not mClsPlan_D_REPORT Is Nothing Then Set mClsPlan_D_REPORT = Nothing
If Not mClsPlan_D Is Nothing Then Set mClsPlan_D = Nothing
If Not mCArray_Plan_REPORT Is Nothing Then Set mCArray_Plan_REPORT = Nothing
If Not mCArray_Plan Is Nothing Then Set mCArray_Plan = Nothing
If Not mCGridEx_Plan Is Nothing Then Set mCGridEx_Plan = Nothing
If Not mCArray_Plan_D Is Nothing Then Set mCArray_Plan_D = Nothing
If Not mCArray_Plan_D_REPORT Is Nothing Then Set mCArray_Plan_D_REPORT = Nothing
If Not mCGridEx_Plan_D Is Nothing Then Set mCGridEx_Plan_D = Nothing
If Not mLock Is Nothing Then Set mLock = Nothing
Unload Me
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function LoadData_Plan_Report(ByRef errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim rowCount As Long
Dim sData As String, sGetValue As String
Dim pData() As String
Dim sFlag As String, sMskDate As String
Dim sUsrCreate As String, sUsrCreateDate As String
Dim sUsrUpdate As String, sUsrUpdateDate As String
Dim i As Long
Dim mServiceName As String
LoadData_Plan_Report = False
mCArray_Plan_REPORT.Clear
mCArray_Plan_D_REPORT.Clear
If Not mClsPlan_D_REPORT Is Nothing Then Set mClsPlan_D_REPORT = Nothing
Set mClsPlan_D_REPORT = New clsPlan

pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", txtYear.Text) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
If Not modUtil.CallService(gSASc, "E5_RepEMSF501", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT
sData = gSASc.SASDGetValue(rcode, ROW_COUNT)
rowCount = val(sData)
ReDim pData(CONST_COL_COUNT - 1) As String
For i = 0 To rowCount - 1
   Call GetData_Array_Report(gSASc, pData, rcode, i)
   mCArray_Plan_REPORT.Add pData
Next
Call LoadClass_Plan_D_REPORT(gSASc, rcode)
LoadData_Plan_Report = True
BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData_Plan")
   err.Raise gErrhandler.LastErrNo, "LoadData_Plan", gErrhandler.LastErrMsg
End Function

Private Function LoadData_Plan(ByRef errcode As Long, ByVal sFlagYearly As String, ByVal sYear As String, ByVal sOrg_ID As String) As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim rowCount As Long
   Dim sData As String, sGetValue As String
   Dim pData() As String
   Dim sFlag As String, sMskDate As String
   Dim sUsrCreate As String, sUsrCreateDate As String
   Dim sUsrUpdate As String, sUsrUpdateDate As String
   Dim i As Long
   Dim mServiceName As String
   LoadData_Plan = False
   mCArray_Plan.Clear
   mCArray_Plan_D.Clear
   If Not mClsPlan_D Is Nothing Then Set mClsPlan_D = Nothing
   Set mClsPlan_D = New clsPlan
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", sYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "FLAG_YEARLY", sFlagYearly) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", sOrg_ID) Then GoTo BEFORE_EXIT
   
   If FlagInsertBetweenYear Then
      If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", "2") Then GoTo BEFORE_EXIT
      If mScreenMasterMode.Mode = Add Then
         If Not SASDAddVar(gSASc, pSASD, "PERIOD", "0") Then GoTo BEFORE_EXIT
      Else
         If Not SASDAddVar(gSASc, pSASD, "PERIOD", lMax_Peraid) Then GoTo BEFORE_EXIT
      End If
   Else
      If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", "1") Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "PERIOD", "0") Then GoTo BEFORE_EXIT
   End If
   
   If Not modUtil.CallService(gSASc, "E5_GetPlanRepair", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   errcode = val(SASDGetValue(gSASc, rcode, "RET_CODE"))
   
   If errcode = RET_DATA_NOT_FOUND And Not FlagInsertBetweenYear Then
      GoTo BEFORE_EXIT
   Else
      If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT
   End If
   lblYear.tag = SASDGetValue(gSASc, rcode, "PLAN_MAJOR_ID")
   sUsrCreate = SASDGetValue(gSASc, rcode, "CREATE_USER")
   sUsrCreateDate = SASDGetValue(gSASc, rcode, "CREATE_DATETIME")
   sUsrUpdate = SASDGetValue(gSASc, rcode, "UPDATE_USER")
   sUsrUpdateDate = SASDGetValue(gSASc, rcode, "UPDATE_DATETIME")
   txtUsrCreate.Text = sUsrCreate
   txtUsrCreateDate.Text = ThaiDate(sUsrCreateDate)
   txtUsrUpdate.Text = sUsrUpdate
   txtUsrUpdateDate.Text = ThaiDate(sUsrUpdateDate)
   mDocSTATUS = SASDGetValue(gSASc, rcode, "STATUS")
   If mScreenMasterMode.Mode <> Add Then
      lYear = SASDGetValue(gSASc, rcode, "BUDGET_YEAR")
      lMax_Peraid = SASDGetValue(gSASc, rcode, "PERIOD")
      
   End If
   
   txtYear.Text = lYear
   txtSeqeunce.Text = lMax_Peraid
   lblYear.Caption = lYear
   
   SignName = SASDGetValue(gSASc, rcode, "REPORT_NAME")
   cboReport_Name.Text = SignName
   SignPos = SASDGetValue(gSASc, rcode, "REPORT_POS")
   txtReport_Pos.Text = SignPos
   If SASDGetValue(gSASc, rcode, "REPORT_DATE") <> "" Then
      signDate = ThaiDate(SASDGetValue(gSASc, rcode, "REPORT_DATE"))
      mskDate(0).Text = signDate
   Else
      mskDate(0).Text = gConstMskDate
      signDate = ""
   End If
   
   PSName = SASDGetValue(gSASc, rcode, "PS_NAME")
   cboPS_Name.Text = PSName
   PSPos = SASDGetValue(gSASc, rcode, "PS_POS")
   txtPS_Pos.Text = PSPos
   If SASDGetValue(gSASc, rcode, "PS_DATE") <> "" Then
      PSDate = ThaiDate(SASDGetValue(gSASc, rcode, "PS_DATE"))
      mskDate(1).Text = PSDate
   Else
      mskDate(1).Text = gConstMskDate
      PSDate = ""
   End If
   
   sData = gSASc.SASDGetValue(rcode, ROW_COUNT)
   rowCount = val(sData)
   ReDim pData(CONST_COL_COUNT - 1) As String
   
   For i = 0 To rowCount - 1
      Call GetData_Array(gSASc, pData, rcode, i)
      mCArray_Plan.Add pData
   Next
   
   Call LoadClass_Plan_D(gSASc, rcode)
   
   mCGridEx_Plan.Rebind
   LoadData_Plan = True


BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData_Plan")
   err.Raise gErrhandler.LastErrNo, "LoadData_Plan", gErrhandler.LastErrMsg
End Function

Private Sub GetData_Array_Report(ByRef mSASc As SASc5CLI.SASc_5, ByRef pData() As String, ByVal rcode As Long, ByVal i As Long)
On Error GoTo ErrHandle
Dim sGetValue As String
   pData(CONST_PLAN_MAJOR_ID) = SASDGetValue_Array(mSASc, rcode, "PLAN_MAJOR_ID", i)
   pData(CONST_PERIOD) = SASDGetValue_Array(mSASc, rcode, "PERIOD", i)
   pData(CONST_BUDGET_YEAR) = SASDGetValue_Array(mSASc, rcode, "BUDGET_YEAR", i)
   pData(CONST_REPORT_NAME) = SASDGetValue_Array(mSASc, rcode, "REPORT_NAME", i)
   pData(CONST_REPORT_POS) = SASDGetValue_Array(mSASc, rcode, "REPORT_POS", i)
   pData(CONST_REPORT_DATE) = SASDGetValue_Array(mSASc, rcode, "REPORT_DATE", i)
   If pData(CONST_REPORT_DATE) <> "" Then
      pData(CONST_REPORT_DATE) = ThaiDate(pData(CONST_REPORT_DATE))
   End If
   pData(CONST_PS_NAME) = SASDGetValue_Array(mSASc, rcode, "PS_NAME", i)
   pData(CONST_PS_POS) = SASDGetValue_Array(mSASc, rcode, "PS_POS", i)
   pData(CONST_PS_DATE) = SASDGetValue_Array(mSASc, rcode, "PS_DATE", i)
   If pData(CONST_PS_DATE) <> "" Then
      pData(CONST_PS_DATE) = ThaiDate(pData(CONST_PS_DATE))
   End If
   pData(CONST_STATUS) = SASDGetValue_Array(mSASc, rcode, "STATUS", i)
   pData(CONST_STATUS_NAME) = SASDGetValue_Array(mSASc, rcode, "STATUS_DESC", i)
   pData(CONST_EQ_ORDER) = SASDGetValue_Array(mSASc, rcode, "EQ_ORDER", i)
   pData(CONST_DOH_NO) = SASDGetValue_Array(mSASc, rcode, "DOH_NO", i)
   pData(CONST_DOH_NO) = Format_Machine(pData(CONST_DOH_NO), True)
   pData(CONST_DOH_NAME) = SASDGetValue_Array(mSASc, rcode, "DOH_NAME", i)
   sGetValue = SASDGetValue_Array(mSASc, rcode, "EQ_MAKE_NAME", i)
   pData(CONST_EQ_MAKE_NAME_MODEL_NAME) = sGetValue & "/" & SASDGetValue_Array(mSASc, rcode, "EQ_MODEL_NAME", i)
   pData(CONST_OWNER_ORG_CODE_SCODE) = SASDGetValue_Array(mSASc, rcode, "OWNER_ORG_CODE_SCODE", i)
   pData(CONST_OWNER_ORG_CODE_SCODE) = Format_OrgAddress(pData(CONST_OWNER_ORG_CODE_SCODE), True)
   pData(CONST_METER) = SASDGetValue_Array(mSASc, rcode, "METER", i)
   pData(CONST_EXCEED) = Format_Number(SASDGetValue_Array(mSASc, rcode, "EXCEED", i), 0, False)
   If val(Trim$(pData(CONST_EXCEED))) > 0 Then
      pData(CONST_EXCEED_NAME) = gConstFLAG_EXCEED_Y
   Else
      pData(CONST_EXCEED_NAME) = gConstFLAG_EXCEED_N
   End If
   pData(CONST_EQ_YY) = SASDGetValue_Array(mSASc, rcode, "EQ_YY", i)
   sGetValue = SASDGetValue_Array(mSASc, rcode, "MONTH10", i)
   If Trim$(sGetValue) = FLAG_Y Then
      pData(CONST_MONTH10) = gConstREPAIR_VALUE
   ElseIf Trim$(sGetValue) = FLAG_N Then
      pData(CONST_MONTH10) = ""
   End If
   
   sGetValue = SASDGetValue_Array(mSASc, rcode, "MONTH11", i)
   If Trim$(sGetValue) = FLAG_Y Then
      pData(CONST_MONTH11) = gConstREPAIR_VALUE
   ElseIf Trim$(sGetValue) = FLAG_N Then
      pData(CONST_MONTH11) = ""
   End If
   
   sGetValue = SASDGetValue_Array(mSASc, rcode, "MONTH12", i)
   If Trim$(sGetValue) = FLAG_Y Then
      pData(CONST_MONTH12) = gConstREPAIR_VALUE
   ElseIf Trim$(sGetValue) = FLAG_N Then
      pData(CONST_MONTH12) = ""
   End If
   
   sGetValue = SASDGetValue_Array(mSASc, rcode, "MONTH1", i)
   If Trim$(sGetValue) = FLAG_Y Then
      pData(CONST_MONTH1) = gConstREPAIR_VALUE
   ElseIf Trim$(sGetValue) = FLAG_N Then
      pData(CONST_MONTH1) = ""
   End If
   
   sGetValue = SASDGetValue_Array(mSASc, rcode, "MONTH2", i)
   If Trim$(sGetValue) = FLAG_Y Then
      pData(CONST_MONTH2) = gConstREPAIR_VALUE
   ElseIf Trim$(sGetValue) = FLAG_N Then
      pData(CONST_MONTH2) = ""
   End If
   
   sGetValue = SASDGetValue_Array(mSASc, rcode, "MONTH3", i)
   If Trim$(sGetValue) = FLAG_Y Then
      pData(CONST_MONTH3) = gConstREPAIR_VALUE
   ElseIf Trim$(sGetValue) = FLAG_N Then
      pData(CONST_MONTH3) = ""
   End If
   
   sGetValue = SASDGetValue_Array(mSASc, rcode, "MONTH4", i)
   If Trim$(sGetValue) = FLAG_Y Then
      pData(CONST_MONTH4) = gConstREPAIR_VALUE
   ElseIf Trim$(sGetValue) = FLAG_N Then
      pData(CONST_MONTH4) = ""
   End If
   
   sGetValue = SASDGetValue_Array(mSASc, rcode, "MONTH5", i)
   If Trim$(sGetValue) = FLAG_Y Then
      pData(CONST_MONTH5) = gConstREPAIR_VALUE
   ElseIf Trim$(sGetValue) = FLAG_N Then
      pData(CONST_MONTH5) = ""
   End If
   
   sGetValue = SASDGetValue_Array(mSASc, rcode, "MONTH6", i)
   If Trim$(sGetValue) = FLAG_Y Then
      pData(CONST_MONTH6) = gConstREPAIR_VALUE
   ElseIf Trim$(sGetValue) = FLAG_N Then
      pData(CONST_MONTH6) = ""
   End If
   
   sGetValue = SASDGetValue_Array(mSASc, rcode, "MONTH7", i)
   If Trim$(sGetValue) = FLAG_Y Then
      pData(CONST_MONTH7) = gConstREPAIR_VALUE
   ElseIf Trim$(sGetValue) = FLAG_N Then
      pData(CONST_MONTH7) = ""
   End If
   
   sGetValue = SASDGetValue_Array(mSASc, rcode, "MONTH8", i)
   If Trim$(sGetValue) = FLAG_Y Then
      pData(CONST_MONTH8) = gConstREPAIR_VALUE
   ElseIf Trim$(sGetValue) = FLAG_N Then
      pData(CONST_MONTH8) = ""
   End If
   
   sGetValue = SASDGetValue_Array(mSASc, rcode, "MONTH9", i)
   If Trim$(sGetValue) = FLAG_Y Then
      pData(CONST_MONTH9) = gConstREPAIR_VALUE
   ElseIf Trim$(sGetValue) = FLAG_N Then
      pData(CONST_MONTH9) = ""
   End If
   
   pData(CONST_EFFORT) = Format_Number(SASDGetValue_Array(mSASc, rcode, "EFFORT", i), 0, False)
   pData(CONST_EST_REPAIR_EXPENSE) = Format_Number(SASDGetValue_Array(mSASc, rcode, "EST_REPAIR_EXPENSE", i), 2, True)
   pData(CONST_EST_PART_EXPENSE) = Format_Number(SASDGetValue_Array(mSASc, rcode, "EST_PART_EXPENSE", i), 2, True)
   pData(CONST_TOTAL) = val(Format_Number(pData(CONST_EST_REPAIR_EXPENSE), 2, False)) + val(Format_Number(pData(CONST_EST_PART_EXPENSE), 2, False))
   pData(CONST_TOTAL) = Format_Number(pData(CONST_TOTAL), 2, True)
   pData(CONST_REMARK_REQ) = SASDGetValue_Array(mSASc, rcode, "REMARK_REQ", i)
   pData(CONST_DOH_ID) = SASDGetValue_Array(mSASc, rcode, "DOH_ID", i)
   pData(CONST_MAJOR_ID) = SASDGetValue_Array(mSASc, rcode, "MAJOR_ID", i)
   pData(CONST_OWNER_ORG_ID) = SASDGetValue_Array(mSASc, rcode, "OWNER_ORG_ID", i)
   pData(CONST_REQ_CREATE_USER) = SASDGetValue_Array(mSASc, rcode, "REQ_CREATE_USER", i)
   pData(CONST_REQ_CREATE_DATETIME) = ThaiDate(SASDGetValue_Array(mSASc, rcode, "REQ_CREATE_DATETIME", i))
   pData(CONST_REQ_UPDATE_USER) = SASDGetValue_Array(mSASc, rcode, "REQ_UPDATE_USER", i)
   pData(CONST_REQ_UPDATE_DATETIME) = ThaiDate(SASDGetValue_Array(mSASc, rcode, "REQ_UPDATE_DATETIME", i))
   pData(CONST_APPROVE_DATE) = ThaiDate(SASDGetValue_Array(mSASc, rcode, "APPROVE_DATE", i), True)
   pData(CONST_FLAG_OWNER_REPAIR) = SASDGetValue_Array(mSASc, rcode, "FLAG_OWNER_REPAIR", i)
   pData(CONST_ORG_ID_REPAIR) = SASDGetValue_Array(mSASc, rcode, "ORG_ID_REPAIR", i)
   pData(CONST_ORG_CODE_SCODE_REPAIR) = SASDGetValue_Array(mSASc, rcode, "ORG_CODE_SCODE_REPAIR", i)
   pData(CONST_BUDGET_REPAIR) = Format_Number(SASDGetValue_Array(mSASc, rcode, "BUDGET_REPAIR", i), 2, True)
   pData(CONST_BUDGET_PART) = Format_Number(SASDGetValue_Array(mSASc, rcode, "BUDGET_PART", i), 2, True)
   pData(CONST_APP_CREATE_USER) = SASDGetValue_Array(mSASc, rcode, "APP_CREATE_USER", i)
   pData(CONST_APP_CREATE_DATETIME) = ThaiDate(SASDGetValue_Array(mSASc, rcode, "APP_CREATE_DATETIME", i))
   pData(CONST_AMOUNT) = Format_Number(SASDGetValue_Array(mSASc, rcode, "AMOUNT", i), 2, True)
   pData(CONST_ECO_LIFE_DOH) = SASDGetValue_Array(mSASc, rcode, "ECO_LIFE_DOH", i)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData_Array")
   err.Raise gErrhandler.LastErrNo, "GetData_Array", gErrhandler.LastErrMsg
End Sub

Private Sub GetData_Array(ByRef mSASc As SASc5CLI.SASc_5, ByRef pData() As String, ByVal rcode As Long, ByVal i As Long)
On Error GoTo ErrHandle
Dim sGetValue As String

   pData(CONST_FLAG_YEARLY) = SASDGetValue_Array(mSASc, rcode, "FLAG_YEARLY", i)
   If Trim$(pData(CONST_FLAG_YEARLY)) = FLAG_Y Then
      pData(CONST_FLAG_YEARLY_NAME) = gConstFLAG_YEARLY_Y
   ElseIf Trim$(pData(CONST_FLAG_YEARLY)) = FLAG_N Then
      pData(CONST_FLAG_YEARLY_NAME) = gConstFLAG_YEARLY_N
   Else
      pData(CONST_FLAG_YEARLY_NAME) = ""
   End If
   
   pData(CONST_STATUS) = SASDGetValue_Array(mSASc, rcode, "STATUS", i)
   pData(CONST_STATUS_NAME) = SASDGetValue_Array(mSASc, rcode, "STATUS_DESC", i)
   pData(CONST_EQ_ORDER) = SASDGetValue_Array(mSASc, rcode, "EQ_ORDER", i)
   pData(CONST_DOH_NO) = SASDGetValue_Array(mSASc, rcode, "DOH_NO", i)
   pData(CONST_DOH_NO) = Format_Machine(pData(CONST_DOH_NO), True)
   pData(CONST_DOH_NAME) = SASDGetValue_Array(mSASc, rcode, "DOH_NAME", i)
   sGetValue = SASDGetValue_Array(mSASc, rcode, "EQ_MAKE_NAME", i)
   pData(CONST_EQ_MAKE_NAME_MODEL_NAME) = sGetValue & "/" & SASDGetValue_Array(mSASc, rcode, "EQ_MODEL_NAME", i)
   pData(CONST_OWNER_ORG_CODE_SCODE) = SASDGetValue_Array(mSASc, rcode, "OWNER_ORG_CODE_SCODE", i)
   pData(CONST_OWNER_ORG_CODE_SCODE) = Format_OrgAddress(pData(CONST_OWNER_ORG_CODE_SCODE), True)
   pData(CONST_METER) = SASDGetValue_Array(mSASc, rcode, "METER", i)
   pData(CONST_EXCEED) = Format_Number(SASDGetValue_Array(mSASc, rcode, "EXCEED", i), 0, False)
   If val(Trim$(pData(CONST_EXCEED))) > 0 Then
      pData(CONST_EXCEED_NAME) = gConstFLAG_EXCEED_Y
   Else
      pData(CONST_EXCEED_NAME) = gConstFLAG_EXCEED_N
   End If
   pData(CONST_EQ_YY) = SASDGetValue_Array(mSASc, rcode, "EQ_YY", i)
   sGetValue = SASDGetValue_Array(mSASc, rcode, "MONTH10", i)
   If Trim$(sGetValue) = FLAG_Y Then
      pData(CONST_MONTH10) = gConstREPAIR_VALUE
   ElseIf Trim$(sGetValue) = FLAG_N Then
      pData(CONST_MONTH10) = ""
   End If
   
   sGetValue = SASDGetValue_Array(mSASc, rcode, "MONTH11", i)
   If Trim$(sGetValue) = FLAG_Y Then
      pData(CONST_MONTH11) = gConstREPAIR_VALUE
   ElseIf Trim$(sGetValue) = FLAG_N Then
      pData(CONST_MONTH11) = ""
   End If
   
   sGetValue = SASDGetValue_Array(mSASc, rcode, "MONTH12", i)
   If Trim$(sGetValue) = FLAG_Y Then
      pData(CONST_MONTH12) = gConstREPAIR_VALUE
   ElseIf Trim$(sGetValue) = FLAG_N Then
      pData(CONST_MONTH12) = ""
   End If
   
   sGetValue = SASDGetValue_Array(mSASc, rcode, "MONTH1", i)
   If Trim$(sGetValue) = FLAG_Y Then
      pData(CONST_MONTH1) = gConstREPAIR_VALUE
   ElseIf Trim$(sGetValue) = FLAG_N Then
      pData(CONST_MONTH1) = ""
   End If
   
   sGetValue = SASDGetValue_Array(mSASc, rcode, "MONTH2", i)
   If Trim$(sGetValue) = FLAG_Y Then
      pData(CONST_MONTH2) = gConstREPAIR_VALUE
   ElseIf Trim$(sGetValue) = FLAG_N Then
      pData(CONST_MONTH2) = ""
   End If
   
   sGetValue = SASDGetValue_Array(mSASc, rcode, "MONTH3", i)
   If Trim$(sGetValue) = FLAG_Y Then
      pData(CONST_MONTH3) = gConstREPAIR_VALUE
   ElseIf Trim$(sGetValue) = FLAG_N Then
      pData(CONST_MONTH3) = ""
   End If
   
   sGetValue = SASDGetValue_Array(mSASc, rcode, "MONTH4", i)
   If Trim$(sGetValue) = FLAG_Y Then
      pData(CONST_MONTH4) = gConstREPAIR_VALUE
   ElseIf Trim$(sGetValue) = FLAG_N Then
      pData(CONST_MONTH4) = ""
   End If
   
   sGetValue = SASDGetValue_Array(mSASc, rcode, "MONTH5", i)
   If Trim$(sGetValue) = FLAG_Y Then
      pData(CONST_MONTH5) = gConstREPAIR_VALUE
   ElseIf Trim$(sGetValue) = FLAG_N Then
      pData(CONST_MONTH5) = ""
   End If
   
   sGetValue = SASDGetValue_Array(mSASc, rcode, "MONTH6", i)
   If Trim$(sGetValue) = FLAG_Y Then
      pData(CONST_MONTH6) = gConstREPAIR_VALUE
   ElseIf Trim$(sGetValue) = FLAG_N Then
      pData(CONST_MONTH6) = ""
   End If
   
   sGetValue = SASDGetValue_Array(mSASc, rcode, "MONTH7", i)
   If Trim$(sGetValue) = FLAG_Y Then
      pData(CONST_MONTH7) = gConstREPAIR_VALUE
   ElseIf Trim$(sGetValue) = FLAG_N Then
      pData(CONST_MONTH7) = ""
   End If
   
   sGetValue = SASDGetValue_Array(mSASc, rcode, "MONTH8", i)
   If Trim$(sGetValue) = FLAG_Y Then
      pData(CONST_MONTH8) = gConstREPAIR_VALUE
   ElseIf Trim$(sGetValue) = FLAG_N Then
      pData(CONST_MONTH8) = ""
   End If
   
   sGetValue = SASDGetValue_Array(mSASc, rcode, "MONTH9", i)
   If Trim$(sGetValue) = FLAG_Y Then
      pData(CONST_MONTH9) = gConstREPAIR_VALUE
   ElseIf Trim$(sGetValue) = FLAG_N Then
      pData(CONST_MONTH9) = ""
   End If
   
   pData(CONST_EFFORT) = Format_Number(SASDGetValue_Array(mSASc, rcode, "EFFORT", i), 0, False)
   pData(CONST_EST_REPAIR_EXPENSE) = Format_Number(SASDGetValue_Array(mSASc, rcode, "EST_REPAIR_EXPENSE", i), 2, True)
   pData(CONST_EST_PART_EXPENSE) = Format_Number(SASDGetValue_Array(mSASc, rcode, "EST_PART_EXPENSE", i), 2, True)
   pData(CONST_TOTAL) = val(Format_Number(pData(CONST_EST_REPAIR_EXPENSE), 2, False)) + val(Format_Number(pData(CONST_EST_PART_EXPENSE), 2, False))
   pData(CONST_TOTAL) = Format_Number(pData(CONST_TOTAL), 2, True)
   pData(CONST_REMARK_REQ) = SASDGetValue_Array(mSASc, rcode, "REMARK_REQ", i)
   pData(CONST_DOH_ID) = SASDGetValue_Array(mSASc, rcode, "DOH_ID", i)
   pData(CONST_MAJOR_ID) = SASDGetValue_Array(mSASc, rcode, "MAJOR_ID", i)
   pData(CONST_OWNER_ORG_ID) = SASDGetValue_Array(mSASc, rcode, "OWNER_ORG_ID", i)
   pData(CONST_REQ_CREATE_USER) = SASDGetValue_Array(mSASc, rcode, "REQ_CREATE_USER", i)
   pData(CONST_REQ_CREATE_DATETIME) = ThaiDate(SASDGetValue_Array(mSASc, rcode, "REQ_CREATE_DATETIME", i))
   pData(CONST_REQ_UPDATE_USER) = SASDGetValue_Array(mSASc, rcode, "REQ_UPDATE_USER", i)
   pData(CONST_REQ_UPDATE_DATETIME) = ThaiDate(SASDGetValue_Array(mSASc, rcode, "REQ_UPDATE_DATETIME", i))
   pData(CONST_APPROVE_DATE) = ThaiDate(SASDGetValue_Array(mSASc, rcode, "APPROVE_DATE", i), True)
   pData(CONST_FLAG_OWNER_REPAIR) = SASDGetValue_Array(mSASc, rcode, "FLAG_OWNER_REPAIR", i)
   pData(CONST_ORG_ID_REPAIR) = SASDGetValue_Array(mSASc, rcode, "ORG_ID_REPAIR", i)
   pData(CONST_ORG_CODE_SCODE_REPAIR) = SASDGetValue_Array(mSASc, rcode, "ORG_CODE_SCODE_REPAIR", i)
   pData(CONST_BUDGET_REPAIR) = Format_Number(SASDGetValue_Array(mSASc, rcode, "BUDGET_REPAIR", i), 2, True)
   pData(CONST_BUDGET_PART) = Format_Number(SASDGetValue_Array(mSASc, rcode, "BUDGET_PART", i), 2, True)
   pData(CONST_APP_CREATE_USER) = SASDGetValue_Array(mSASc, rcode, "APP_CREATE_USER", i)
   pData(CONST_APP_CREATE_DATETIME) = ThaiDate(SASDGetValue_Array(mSASc, rcode, "APP_CREATE_DATETIME", i))
   pData(CONST_AMOUNT) = Format_Number(SASDGetValue_Array(mSASc, rcode, "AMOUNT", i), 2, True)
   pData(CONST_ECO_LIFE_DOH) = SASDGetValue_Array(mSASc, rcode, "ECO_LIFE_DOH", i)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData_Array")
   err.Raise gErrhandler.LastErrNo, "GetData_Array", gErrhandler.LastErrMsg
End Sub

Private Sub grdEX_Plan_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim sMajor_ID As String
Dim errcode As Long

If grdEX_Plan.ItemCount = 1 Then
   If mScreenMasterMode.Mode = Initial Then
      Call FillData
   Else
      If mScreenMasterMode.Mode = Edit Then     'case edit
         If mScreenDetailMode.Mode <> Add Then
            Call FillData
         End If
      End If
   End If
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdEX_Plan_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdEX_Plan_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim sMajor_ID As String
Dim errcode As Long

If grdEX_Plan.ItemCount > 1 Then
   If mScreenMasterMode.Mode = Initial Then
      Call FillData
   Else
      If mScreenMasterMode.Mode = Edit Then     'case edit
         If mScreenDetailMode.Mode <> Add Then
            Call FillData
         End If
      Else
         If mScreenDetailMode.Mode <> Add Then
            Call FillData
         End If
      End If
   End If
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdEX_Plan_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskMachine_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

txtMachineDesc.Text = ""
MskMachine.tag = ""

txtMeter.Text = ""

Call Show_Amount(0)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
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
 If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then  'ในเงินทุน
    sFormat = gConstMachineFormat9
 Else 'นอกเงินทุน
    sFormat = gConstMachineFormat8
 End If
   
   
If KeyCode = vbKeyReturn Then
   If MskMachine.Text <> sFormat Then
      If Not Validate_MskMachine(MskMachine, True, "หมายเลขเครื่องจักรกล") Then
         GoTo BEFORE_EXIT
      Else
         If Not GetMachine_No Then GoTo BEFORE_EXIT
         
      End If
   End If
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskMachine_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEffort_GotFocus()
On Error GoTo ErrHandle

Call SetReplaceFormatNumberTextBox(txtEffort, 0, False)
Call SetHighLightTextBox(txtEffort)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEffort_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEffort_LostFocus()
On Error GoTo ErrHandle

Call SetReplaceFormatNumberTextBox(txtEffort, 0, True)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEffort_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEst_Part_Expense_GotFocus()
On Error GoTo ErrHandle

Call SetReplaceFormatNumberTextBox(txtEst_Part_Expense, 2, False)
Call SetHighLightTextBox(txtEst_Part_Expense)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEst_Part_Expense_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEst_Part_Expense_LostFocus()
On Error GoTo ErrHandle

Call SetReplaceFormatNumberTextBox(txtEst_Part_Expense, 2, True)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEst_Part_Expense_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEst_Repair_Expense_GotFocus()
On Error GoTo ErrHandle

Call SetReplaceFormatNumberTextBox(txtEst_Repair_Expense, 2, False)
Call SetHighLightTextBox(txtEst_Repair_Expense)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEst_Repair_Expense_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEst_Repair_Expense_LostFocus()
On Error GoTo ErrHandle

Call SetReplaceFormatNumberTextBox(txtEst_Repair_Expense, 2, True)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEst_Repair_Expense_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMeter_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtMeter)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMeter_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPriority_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtPriority)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPriority_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function Update_ToDB() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String, sThaiData As String
Dim i As Long, k As Long, lngRowCount As Long
Dim in_PLAN_MAJOR_ID As String, in_BUDGET_YEAR As String
Dim in_ORG_ID As String, in_ORG_ID_PLAN As String
Dim in_ORG_CENTER As String, in_FLAG_YEARLY As String
Dim in_DOH_ID As String, in_OWNER_ORG_ID As String
Dim in_EQ_ORDER As String, in_MONTH10 As String
Dim in_MONTH11 As String, in_MONTH12 As String
Dim in_MONTH1 As String, in_MONTH2 As String
Dim in_MONTH3 As String, in_MONTH4 As String
Dim in_MONTH5 As String, in_MONTH6 As String
Dim in_MONTH7 As String, in_MONTH8 As String
Dim in_MONTH9 As String, in_EFFORT As String
Dim in_EST_REPAIR_EXPENSE As String, in_EST_PART_EXPENSE As String
Dim in_REMARK_REQ As String, in_ROW_COUNT_PLAN_D As String
Dim sMajor_ID As String, in_EQ_SYSTEM_ID As String
Dim in_METER As String
Dim mServiceName As String
Dim mArrayActionSys As CGrdArray
Dim ReportDate As String
Dim PSDate As String
Dim FlagUpdateBetaween As Long
Update_ToDB = False


in_PLAN_MAJOR_ID = Trim$(lblYear.tag)
in_BUDGET_YEAR = Trim$(lblYear.Caption)
in_ORG_ID = gUser.ORG_ID
Call SplitOrg_Tag(in_ORG_ID_PLAN, in_ORG_CENTER)
If bModeDaliy Then in_FLAG_YEARLY = FLAG_Y Else in_FLAG_YEARLY = FLAG_N
Set mArrayActionSys = New CGrdArray
Call mArrayActionSys.init(CONST_COL_COUNT_D)

If Trim$(mskDate(0).Text) <> gConstMskDate Then
   ReportDate = DateDMY2YMD(mskDate(0).Text)
Else
   ReportDate = ""
End If

If Trim$(mskDate(1).Text) <> gConstMskDate Then
   PSDate = DateDMY2YMD(mskDate(1).Text)
Else
   PSDate = ""
End If

pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "PLAN_MAJOR_ID", in_PLAN_MAJOR_ID) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", in_BUDGET_YEAR) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_ID", in_ORG_ID) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_ID_PLAN", in_ORG_ID_PLAN) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_CENTER", in_ORG_CENTER) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "FLAG_YEARLY", in_FLAG_YEARLY) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "REPORT_NAME", Trim$(cboReport_Name.Text)) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "REPORT_POS", Trim$(txtReport_Pos.Text)) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "REPORT_DATE", ReportDate) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "PS_NAME", Trim$(cboPS_Name.Text)) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "PS_POS", Trim$(txtPS_Pos.Text)) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "PS_DATE", PSDate) Then GoTo BEFORE_EXIT

'ROW_COUNT
FlagUpdateBetaween = 0
lngRowCount = 0
For i = 1 To mCArray_Plan.ItemCount
   If Not bModeDaliy Then  ' ถ้าเข้ามาเป็นระหว่างปี เอา เฉพาะ ระหว่างปี
      If Trim$(mCArray_Plan.data(i, CONST_FLAG_YEARLY)) = FLAG_Y Then GoTo STEP_OUT
   End If
   If Trim$(mCArray_Plan.data(i, CONST_FLAG_YEARLY)) = FLAG_N Then
      FlagUpdateBetaween = FlagUpdateBetaween + 1
   End If
   
   If Trim$(mCArray_Plan.data(i, CONST_STATUS)) <> gMajorStatus.MAJOR_STATUS_WAIT_CODE Then GoTo STEP_OUT
   in_DOH_ID = Trim$(mCArray_Plan.data(i, CONST_DOH_ID))
   in_OWNER_ORG_ID = Trim$(mCArray_Plan.data(i, CONST_OWNER_ORG_ID))
   in_EQ_ORDER = Trim$(mCArray_Plan.data(i, CONST_EQ_ORDER))
   in_METER = Format_Number(Trim$(mCArray_Plan.data(i, CONST_METER)), 0, False)
   If Trim$(mCArray_Plan.data(i, CONST_MONTH1)) = gConstREPAIR_VALUE Then in_MONTH1 = FLAG_Y Else in_MONTH1 = FLAG_N
   If Trim$(mCArray_Plan.data(i, CONST_MONTH2)) = gConstREPAIR_VALUE Then in_MONTH2 = FLAG_Y Else in_MONTH2 = FLAG_N
   If Trim$(mCArray_Plan.data(i, CONST_MONTH3)) = gConstREPAIR_VALUE Then in_MONTH3 = FLAG_Y Else in_MONTH3 = FLAG_N
   If Trim$(mCArray_Plan.data(i, CONST_MONTH4)) = gConstREPAIR_VALUE Then in_MONTH4 = FLAG_Y Else in_MONTH4 = FLAG_N
   If Trim$(mCArray_Plan.data(i, CONST_MONTH5)) = gConstREPAIR_VALUE Then in_MONTH5 = FLAG_Y Else in_MONTH5 = FLAG_N
   If Trim$(mCArray_Plan.data(i, CONST_MONTH6)) = gConstREPAIR_VALUE Then in_MONTH6 = FLAG_Y Else in_MONTH6 = FLAG_N
   If Trim$(mCArray_Plan.data(i, CONST_MONTH7)) = gConstREPAIR_VALUE Then in_MONTH7 = FLAG_Y Else in_MONTH7 = FLAG_N
   If Trim$(mCArray_Plan.data(i, CONST_MONTH8)) = gConstREPAIR_VALUE Then in_MONTH8 = FLAG_Y Else in_MONTH8 = FLAG_N
   If Trim$(mCArray_Plan.data(i, CONST_MONTH9)) = gConstREPAIR_VALUE Then in_MONTH9 = FLAG_Y Else in_MONTH9 = FLAG_N
   If Trim$(mCArray_Plan.data(i, CONST_MONTH10)) = gConstREPAIR_VALUE Then in_MONTH10 = FLAG_Y Else in_MONTH10 = FLAG_N
   If Trim$(mCArray_Plan.data(i, CONST_MONTH11)) = gConstREPAIR_VALUE Then in_MONTH11 = FLAG_Y Else in_MONTH11 = FLAG_N
   If Trim$(mCArray_Plan.data(i, CONST_MONTH12)) = gConstREPAIR_VALUE Then in_MONTH12 = FLAG_Y Else in_MONTH12 = FLAG_N
   in_EFFORT = UnFormat_Number(Trim$(mCArray_Plan.data(i, CONST_EFFORT)), 0)
   in_EST_REPAIR_EXPENSE = Format_Number(Trim$(mCArray_Plan.data(i, CONST_EST_REPAIR_EXPENSE)), 2, False)
   in_EST_PART_EXPENSE = Format_Number(Trim$(mCArray_Plan.data(i, CONST_EST_PART_EXPENSE)), 2, False)
   in_REMARK_REQ = Trim$(mCArray_Plan.data(i, CONST_REMARK_REQ))
   '############# GET  PLAN DETAIL #####################33
   mArrayActionSys.Clear
   sMajor_ID = Trim$(mCArray_Plan.data(i, CONST_MAJOR_ID))
   Call mClsPlan_D.ActionData(sMajor_ID, mArrayActionSys)
   If mArrayActionSys.ItemCount > 0 Then
      in_ROW_COUNT_PLAN_D = CStr(mArrayActionSys.ItemCount)
      If Not SASDAddVar_Array(gSASc, pSASD, "ROW_COUNT_PLAN_D", in_ROW_COUNT_PLAN_D, lngRowCount) Then GoTo BEFORE_EXIT
   Else
      in_ROW_COUNT_PLAN_D = "0"
      If Not SASDAddVar_Array(gSASc, pSASD, "ROW_COUNT_PLAN_D", in_ROW_COUNT_PLAN_D, lngRowCount) Then GoTo BEFORE_EXIT
   End If
   For k = 1 To mArrayActionSys.ItemCount
      in_EQ_SYSTEM_ID = Trim$(mArrayActionSys.data(k, CONST_EQ_SYSTEM_ID_D))
      If Not SASDAddVar_Array(gSASc, pSASD, "ROW_COUNT_PLAN_D[" & lngRowCount & "]" & "EQ_SYSTEM_ID", in_EQ_SYSTEM_ID, k - 1) Then GoTo BEFORE_EXIT
   Next
   If Not SASDAddVar_Array(gSASc, pSASD, "DOH_ID", in_DOH_ID, lngRowCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSASc, pSASD, "OWNER_ORG_ID", in_OWNER_ORG_ID, lngRowCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSASc, pSASD, "EQ_ORDER", in_EQ_ORDER, lngRowCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSASc, pSASD, "METER", in_METER, lngRowCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSASc, pSASD, "MONTH1", in_MONTH1, lngRowCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSASc, pSASD, "MONTH2", in_MONTH2, lngRowCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSASc, pSASD, "MONTH3", in_MONTH3, lngRowCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSASc, pSASD, "MONTH4", in_MONTH4, lngRowCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSASc, pSASD, "MONTH5", in_MONTH5, lngRowCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSASc, pSASD, "MONTH6", in_MONTH6, lngRowCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSASc, pSASD, "MONTH7", in_MONTH7, lngRowCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSASc, pSASD, "MONTH8", in_MONTH8, lngRowCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSASc, pSASD, "MONTH9", in_MONTH9, lngRowCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSASc, pSASD, "MONTH10", in_MONTH10, lngRowCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSASc, pSASD, "MONTH11", in_MONTH11, lngRowCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSASc, pSASD, "MONTH12", in_MONTH12, lngRowCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSASc, pSASD, "EFFORT", in_EFFORT, lngRowCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSASc, pSASD, "EST_REPAIR_EXPENSE", in_EST_REPAIR_EXPENSE, lngRowCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSASc, pSASD, "EST_PART_EXPENSE", in_EST_PART_EXPENSE, lngRowCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSASc, pSASD, "REMARK_REQ", in_REMARK_REQ, lngRowCount) Then GoTo BEFORE_EXIT
   lngRowCount = lngRowCount + 1
STEP_OUT:
   '---------  ไม่ ใช่ W
Next
If FlagInsertBetweenYear Then
   If FlagUpdateBetaween <= 0 Then
      Call GetResMsg(0, "กรุณาเพิ่มข้อมูล เครื่องจักรกลระหว่างปี อย่างน้อย 1 รายการ", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      GoTo BEFORE_EXIT
   End If
End If

If Not SASDAddVar(gSASc, pSASD, "ROW_COUNT_PLAN", CStr(lngRowCount)) Then GoTo BEFORE_EXIT
If Not modUtil.CallService(gSASc, "E5_UpdPlanRepair", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
If Not SASDShow_Return_Update(gSASc, rcode) Then GoTo BEFORE_EXIT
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
Dim sData As String, sThaiData As String
Dim i As Long, k As Long, lngRowCount As Long
Dim in_BUDGET_YEAR As String
Dim in_ORG_ID As String, in_ORG_ID_PLAN As String
Dim in_ORG_CENTER As String, in_FLAG_YEARLY As String
Dim in_DOH_ID As String, in_OWNER_ORG_ID As String
Dim in_EQ_ORDER As String, in_MONTH10 As String
Dim in_MONTH11 As String, in_MONTH12 As String
Dim in_MONTH1 As String, in_MONTH2 As String
Dim in_MONTH3 As String, in_MONTH4 As String
Dim in_MONTH5 As String, in_MONTH6 As String
Dim in_MONTH7 As String, in_MONTH8 As String
Dim in_MONTH9 As String, in_EFFORT As String
Dim in_EST_REPAIR_EXPENSE As String, in_EST_PART_EXPENSE As String
Dim in_REMARK_REQ As String, in_ROW_COUNT_PLAN_D As String
Dim sMajor_ID As String, in_EQ_SYSTEM_ID As String
Dim in_ORG_LEVEL As String, in_ORG_TASK As String
Dim in_METER As String
Dim mServiceName As String
Dim mArrayActionSys As CGrdArray
Dim ReportDate As String
Dim PSDate As String

Insert_ToDB = False

in_ORG_LEVEL = gUser.Org_Level
in_ORG_TASK = gUser.ORG_TASK
in_BUDGET_YEAR = Trim$(lblYear.Caption)
Call SplitOrg_Tag(in_ORG_ID, in_ORG_CENTER)
in_ORG_CENTER = gUser.Org_Center
If bModeDaliy Then in_FLAG_YEARLY = FLAG_Y Else in_FLAG_YEARLY = FLAG_N
Set mArrayActionSys = New CGrdArray
Call mArrayActionSys.init(CONST_COL_COUNT_D)

If Trim$(mskDate(0).Text) <> gConstMskDate Then
   ReportDate = DateDMY2YMD(mskDate(0).Text)
Else
   ReportDate = ""
End If

If Trim$(mskDate(1).Text) <> gConstMskDate Then
   PSDate = DateDMY2YMD(mskDate(1).Text)
Else
   PSDate = ""
End If

pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", in_BUDGET_YEAR) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_ID", in_ORG_ID) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_LEVEL", in_ORG_LEVEL) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_TASK", in_ORG_TASK) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_CENTER", in_ORG_CENTER) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "FLAG_YEARLY", in_FLAG_YEARLY) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "REPORT_NAME", Trim$(cboReport_Name.Text)) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "REPORT_POS", Trim$(cboReport_Name.Text2)) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "REPORT_DATE", ReportDate) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "PS_NAME", Trim$(cboPS_Name.Text)) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "PS_POS", Trim$(cboPS_Name.Text2)) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "PS_DATE", PSDate) Then GoTo BEFORE_EXIT

'ROW_COUNT

lngRowCount = 0
For i = 1 To mCArray_Plan.ItemCount
   
   in_DOH_ID = Trim$(mCArray_Plan.data(i, CONST_DOH_ID))
   in_OWNER_ORG_ID = Trim$(mCArray_Plan.data(i, CONST_OWNER_ORG_ID))
   in_EQ_ORDER = Trim$(mCArray_Plan.data(i, CONST_EQ_ORDER))
   in_METER = Format_Number(Trim$(mCArray_Plan.data(i, CONST_METER)), 0, False)
   If Trim$(mCArray_Plan.data(i, CONST_MONTH1)) = gConstREPAIR_VALUE Then in_MONTH1 = FLAG_Y Else in_MONTH1 = FLAG_N
   If Trim$(mCArray_Plan.data(i, CONST_MONTH2)) = gConstREPAIR_VALUE Then in_MONTH2 = FLAG_Y Else in_MONTH2 = FLAG_N
   If Trim$(mCArray_Plan.data(i, CONST_MONTH3)) = gConstREPAIR_VALUE Then in_MONTH3 = FLAG_Y Else in_MONTH3 = FLAG_N
   If Trim$(mCArray_Plan.data(i, CONST_MONTH4)) = gConstREPAIR_VALUE Then in_MONTH4 = FLAG_Y Else in_MONTH4 = FLAG_N
   If Trim$(mCArray_Plan.data(i, CONST_MONTH5)) = gConstREPAIR_VALUE Then in_MONTH5 = FLAG_Y Else in_MONTH5 = FLAG_N
   If Trim$(mCArray_Plan.data(i, CONST_MONTH6)) = gConstREPAIR_VALUE Then in_MONTH6 = FLAG_Y Else in_MONTH6 = FLAG_N
   If Trim$(mCArray_Plan.data(i, CONST_MONTH7)) = gConstREPAIR_VALUE Then in_MONTH7 = FLAG_Y Else in_MONTH7 = FLAG_N
   If Trim$(mCArray_Plan.data(i, CONST_MONTH8)) = gConstREPAIR_VALUE Then in_MONTH8 = FLAG_Y Else in_MONTH8 = FLAG_N
   If Trim$(mCArray_Plan.data(i, CONST_MONTH9)) = gConstREPAIR_VALUE Then in_MONTH9 = FLAG_Y Else in_MONTH9 = FLAG_N
   If Trim$(mCArray_Plan.data(i, CONST_MONTH10)) = gConstREPAIR_VALUE Then in_MONTH10 = FLAG_Y Else in_MONTH10 = FLAG_N
   If Trim$(mCArray_Plan.data(i, CONST_MONTH11)) = gConstREPAIR_VALUE Then in_MONTH11 = FLAG_Y Else in_MONTH11 = FLAG_N
   If Trim$(mCArray_Plan.data(i, CONST_MONTH12)) = gConstREPAIR_VALUE Then in_MONTH12 = FLAG_Y Else in_MONTH12 = FLAG_N
   in_EFFORT = UnFormat_Number(mCArray_Plan.data(i, CONST_EFFORT), 0)
   in_EST_REPAIR_EXPENSE = Format_Number(Trim$(mCArray_Plan.data(i, CONST_EST_REPAIR_EXPENSE)), 2, False)
   in_EST_PART_EXPENSE = Format_Number(Trim$(mCArray_Plan.data(i, CONST_EST_PART_EXPENSE)), 2, False)
   in_REMARK_REQ = Trim$(mCArray_Plan.data(i, CONST_REMARK_REQ))
   '############# GET PLAN DETAIL #####################33
   mArrayActionSys.Clear
   sMajor_ID = Trim$(mCArray_Plan.data(i, CONST_MAJOR_ID))
   Call mClsPlan_D.ActionData(sMajor_ID, mArrayActionSys)
   If mArrayActionSys.ItemCount > 0 Then
      in_ROW_COUNT_PLAN_D = CStr(mArrayActionSys.ItemCount)
      If Not SASDAddVar_Array(gSASc, pSASD, "ROW_COUNT_PLAN_D", in_ROW_COUNT_PLAN_D, lngRowCount) Then GoTo BEFORE_EXIT
   Else
      in_ROW_COUNT_PLAN_D = "0"
      If Not SASDAddVar_Array(gSASc, pSASD, "ROW_COUNT_PLAN_D", in_ROW_COUNT_PLAN_D, lngRowCount) Then GoTo BEFORE_EXIT
   End If
   For k = 1 To mArrayActionSys.ItemCount
      in_EQ_SYSTEM_ID = Trim$(mArrayActionSys.data(k, CONST_EQ_SYSTEM_ID_D))
      If Not SASDAddVar_Array(gSASc, pSASD, "ROW_COUNT_PLAN_D[" & lngRowCount & "]" & "EQ_SYSTEM_ID", in_EQ_SYSTEM_ID, k - 1) Then GoTo BEFORE_EXIT
   Next
   If Not SASDAddVar_Array(gSASc, pSASD, "DOH_ID", in_DOH_ID, lngRowCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSASc, pSASD, "OWNER_ORG_ID", in_OWNER_ORG_ID, lngRowCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSASc, pSASD, "EQ_ORDER", in_EQ_ORDER, lngRowCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSASc, pSASD, "METER", in_METER, lngRowCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSASc, pSASD, "MONTH1", in_MONTH1, lngRowCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSASc, pSASD, "MONTH2", in_MONTH2, lngRowCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSASc, pSASD, "MONTH3", in_MONTH3, lngRowCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSASc, pSASD, "MONTH4", in_MONTH4, lngRowCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSASc, pSASD, "MONTH5", in_MONTH5, lngRowCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSASc, pSASD, "MONTH6", in_MONTH6, lngRowCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSASc, pSASD, "MONTH7", in_MONTH7, lngRowCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSASc, pSASD, "MONTH8", in_MONTH8, lngRowCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSASc, pSASD, "MONTH9", in_MONTH9, lngRowCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSASc, pSASD, "MONTH10", in_MONTH10, lngRowCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSASc, pSASD, "MONTH11", in_MONTH11, lngRowCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSASc, pSASD, "MONTH12", in_MONTH12, lngRowCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSASc, pSASD, "EFFORT", in_EFFORT, lngRowCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSASc, pSASD, "EST_REPAIR_EXPENSE", in_EST_REPAIR_EXPENSE, lngRowCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSASc, pSASD, "EST_PART_EXPENSE", in_EST_PART_EXPENSE, lngRowCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSASc, pSASD, "REMARK_REQ", in_REMARK_REQ, lngRowCount) Then GoTo BEFORE_EXIT
   lngRowCount = lngRowCount + 1

Next
'   If Not SASDAddVar(gSASc, pSASD, "ROW_COUNT_EQ", CStr(lngRowCount)) Then GoTo BEFORE_EXIT
'   If Not modUtil.CallService(gSASc, "E5_InsPlanRepairBetweenYear", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ROW_COUNT_PLAN", CStr(lngRowCount)) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSASc, "E5_InsPlanRepair", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSASc, rcode) Then GoTo BEFORE_EXIT
Insert_ToDB = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Insert_ToDB")
   err.Raise gErrhandler.LastErrNo, "Insert_ToDB", gErrhandler.LastErrMsg
End Function

Private Function Insert_ToDBPlanRepairBetweenYear() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String, sThaiData As String
Dim i As Long, k As Long, lngRowCount As Long
Dim in_BUDGET_YEAR As String
Dim in_ORG_ID As String, in_ORG_ID_PLAN As String
Dim in_ORG_CENTER As String, in_FLAG_YEARLY As String
Dim in_DOH_ID As String, in_OWNER_ORG_ID As String
Dim in_EQ_ORDER As String, in_MONTH10 As String
Dim in_MONTH11 As String, in_MONTH12 As String
Dim in_MONTH1 As String, in_MONTH2 As String
Dim in_MONTH3 As String, in_MONTH4 As String
Dim in_MONTH5 As String, in_MONTH6 As String
Dim in_MONTH7 As String, in_MONTH8 As String
Dim in_MONTH9 As String, in_EFFORT As String
Dim in_EST_REPAIR_EXPENSE As String, in_EST_PART_EXPENSE As String
Dim in_REMARK_REQ As String, in_ROW_COUNT_PLAN_D As String
Dim sMajor_ID As String, in_EQ_SYSTEM_ID As String
Dim in_ORG_LEVEL As String, in_ORG_TASK As String
Dim in_METER As String
Dim mServiceName As String
Dim mArrayActionSys As CGrdArray
Dim ReportDate As String
Dim PSDate As String

Insert_ToDBPlanRepairBetweenYear = False

in_ORG_LEVEL = gUser.Org_Level
in_ORG_TASK = gUser.ORG_TASK
in_BUDGET_YEAR = Trim$(lblYear.Caption)
Call SplitOrg_Tag(in_ORG_ID, in_ORG_CENTER)
in_ORG_CENTER = gUser.Org_Center
If bModeDaliy Then in_FLAG_YEARLY = FLAG_Y Else in_FLAG_YEARLY = FLAG_N
Set mArrayActionSys = New CGrdArray
Call mArrayActionSys.init(CONST_COL_COUNT_D)

If Trim$(mskDate(0).Text) <> gConstMskDate Then
   ReportDate = DateDMY2YMD(mskDate(0).Text)
Else
   ReportDate = ""
End If

If Trim$(mskDate(1).Text) <> gConstMskDate Then
   PSDate = DateDMY2YMD(mskDate(1).Text)
Else
   PSDate = ""
End If

pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", in_BUDGET_YEAR) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_ID", in_ORG_ID) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_LEVEL", in_ORG_LEVEL) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_TASK", in_ORG_TASK) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_CENTER", in_ORG_CENTER) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "FLAG_YEARLY", in_FLAG_YEARLY) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "REPORT_NAME", Trim$(cboReport_Name.Text)) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "REPORT_POS", Trim$(cboReport_Name.Text2)) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "REPORT_DATE", ReportDate) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "PS_NAME", Trim$(cboPS_Name.Text)) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "PS_POS", Trim$(cboPS_Name.Text2)) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "PS_DATE", PSDate) Then GoTo BEFORE_EXIT

'ROW_COUNT

lngRowCount = 0
For i = 1 To mCArray_Plan.ItemCount
   If Trim$(mCArray_Plan.data(i, CONST_FLAG_YEARLY)) = FLAG_N Then
      in_DOH_ID = Trim$(mCArray_Plan.data(i, CONST_DOH_ID))
      in_OWNER_ORG_ID = Trim$(mCArray_Plan.data(i, CONST_OWNER_ORG_ID))
      in_EQ_ORDER = Trim$(mCArray_Plan.data(i, CONST_EQ_ORDER))
      in_METER = Format_Number(Trim$(mCArray_Plan.data(i, CONST_METER)), 0, False)
      If Trim$(mCArray_Plan.data(i, CONST_MONTH1)) = gConstREPAIR_VALUE Then in_MONTH1 = FLAG_Y Else in_MONTH1 = FLAG_N
      If Trim$(mCArray_Plan.data(i, CONST_MONTH2)) = gConstREPAIR_VALUE Then in_MONTH2 = FLAG_Y Else in_MONTH2 = FLAG_N
      If Trim$(mCArray_Plan.data(i, CONST_MONTH3)) = gConstREPAIR_VALUE Then in_MONTH3 = FLAG_Y Else in_MONTH3 = FLAG_N
      If Trim$(mCArray_Plan.data(i, CONST_MONTH4)) = gConstREPAIR_VALUE Then in_MONTH4 = FLAG_Y Else in_MONTH4 = FLAG_N
      If Trim$(mCArray_Plan.data(i, CONST_MONTH5)) = gConstREPAIR_VALUE Then in_MONTH5 = FLAG_Y Else in_MONTH5 = FLAG_N
      If Trim$(mCArray_Plan.data(i, CONST_MONTH6)) = gConstREPAIR_VALUE Then in_MONTH6 = FLAG_Y Else in_MONTH6 = FLAG_N
      If Trim$(mCArray_Plan.data(i, CONST_MONTH7)) = gConstREPAIR_VALUE Then in_MONTH7 = FLAG_Y Else in_MONTH7 = FLAG_N
      If Trim$(mCArray_Plan.data(i, CONST_MONTH8)) = gConstREPAIR_VALUE Then in_MONTH8 = FLAG_Y Else in_MONTH8 = FLAG_N
      If Trim$(mCArray_Plan.data(i, CONST_MONTH9)) = gConstREPAIR_VALUE Then in_MONTH9 = FLAG_Y Else in_MONTH9 = FLAG_N
      If Trim$(mCArray_Plan.data(i, CONST_MONTH10)) = gConstREPAIR_VALUE Then in_MONTH10 = FLAG_Y Else in_MONTH10 = FLAG_N
      If Trim$(mCArray_Plan.data(i, CONST_MONTH11)) = gConstREPAIR_VALUE Then in_MONTH11 = FLAG_Y Else in_MONTH11 = FLAG_N
      If Trim$(mCArray_Plan.data(i, CONST_MONTH12)) = gConstREPAIR_VALUE Then in_MONTH12 = FLAG_Y Else in_MONTH12 = FLAG_N
      in_EFFORT = UnFormat_Number(mCArray_Plan.data(i, CONST_EFFORT), 0)
      in_EST_REPAIR_EXPENSE = Format_Number(Trim$(mCArray_Plan.data(i, CONST_EST_REPAIR_EXPENSE)), 2, False)
      in_EST_PART_EXPENSE = Format_Number(Trim$(mCArray_Plan.data(i, CONST_EST_PART_EXPENSE)), 2, False)
      in_REMARK_REQ = Trim$(mCArray_Plan.data(i, CONST_REMARK_REQ))
      '############# GET PLAN DETAIL #####################33
      mArrayActionSys.Clear
      sMajor_ID = Trim$(mCArray_Plan.data(i, CONST_MAJOR_ID))
      Call mClsPlan_D.ActionData(sMajor_ID, mArrayActionSys)
      If mArrayActionSys.ItemCount > 0 Then
         in_ROW_COUNT_PLAN_D = CStr(mArrayActionSys.ItemCount)
         If Not SASDAddVar_Array(gSASc, pSASD, "ROW_COUNT_PLAN_D", in_ROW_COUNT_PLAN_D, lngRowCount) Then GoTo BEFORE_EXIT
      Else
         in_ROW_COUNT_PLAN_D = "0"
         If Not SASDAddVar_Array(gSASc, pSASD, "ROW_COUNT_PLAN_D", in_ROW_COUNT_PLAN_D, lngRowCount) Then GoTo BEFORE_EXIT
      End If
      For k = 1 To mArrayActionSys.ItemCount
         in_EQ_SYSTEM_ID = Trim$(mArrayActionSys.data(k, CONST_EQ_SYSTEM_ID_D))
         If Not SASDAddVar_Array(gSASc, pSASD, "ROW_COUNT_PLAN_D[" & lngRowCount & "]" & "EQ_SYSTEM_ID", in_EQ_SYSTEM_ID, k - 1) Then GoTo BEFORE_EXIT
      Next
      If Not SASDAddVar_Array(gSASc, pSASD, "DOH_ID", in_DOH_ID, lngRowCount) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "OWNER_ORG_ID", in_OWNER_ORG_ID, lngRowCount) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "EQ_ORDER", in_EQ_ORDER, lngRowCount) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "METER", in_METER, lngRowCount) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "MONTH1", in_MONTH1, lngRowCount) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "MONTH2", in_MONTH2, lngRowCount) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "MONTH3", in_MONTH3, lngRowCount) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "MONTH4", in_MONTH4, lngRowCount) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "MONTH5", in_MONTH5, lngRowCount) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "MONTH6", in_MONTH6, lngRowCount) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "MONTH7", in_MONTH7, lngRowCount) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "MONTH8", in_MONTH8, lngRowCount) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "MONTH9", in_MONTH9, lngRowCount) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "MONTH10", in_MONTH10, lngRowCount) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "MONTH11", in_MONTH11, lngRowCount) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "MONTH12", in_MONTH12, lngRowCount) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "EFFORT", in_EFFORT, lngRowCount) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "EST_REPAIR_EXPENSE", in_EST_REPAIR_EXPENSE, lngRowCount) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "EST_PART_EXPENSE", in_EST_PART_EXPENSE, lngRowCount) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "REMARK_REQ", in_REMARK_REQ, lngRowCount) Then GoTo BEFORE_EXIT
      lngRowCount = lngRowCount + 1
   End If
Next

If lngRowCount = 0 Then
   Call GetResMsg(0, "กรุณาเพิ่มข้อมูล เครื่องจักรกลระหว่างปี อย่างน้อย 1 รายการ", , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   GoTo BEFORE_EXIT
End If

   If Not SASDAddVar(gSASc, pSASD, "ROW_COUNT_EQ", CStr(lngRowCount)) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSASc, "E5_InsPlanRepairBetweenYear", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSASc, rcode) Then GoTo BEFORE_EXIT
Insert_ToDBPlanRepairBetweenYear = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Insert_ToDBPlanRepairBetweenYear")
   err.Raise gErrhandler.LastErrNo, "Insert_ToDBPlanRepairBetweenYear", gErrhandler.LastErrMsg
End Function

Private Sub cmdDate_Click(index As Integer)
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate(index))
   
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

'######################## COMBO OFFICER #################################

Private Sub LoadDataOfficer()
On Error GoTo ErrHandle

   cboReport_Name.Clone = gCboOfficer
   cboReport_Name.LockLevel = cbsOffice
   
   cboPS_Name.Clone = gCboOfficer
   cboPS_Name.LockLevel = cbsOffice
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataOfficer")
   err.Raise gErrhandler.LastErrNo, "SetTab", gErrhandler.LastErrMsg
End Sub

Private Sub cboReport_Name_Click()
   txtReport_Pos.Text = cboReport_Name.Text2
End Sub

Private Sub cboReport_Name_Change()
   txtReport_Pos.Text = cboReport_Name.Text2
End Sub

Private Sub cboPS_Name_Click()
   txtPS_Pos.Text = cboPS_Name.Text2
End Sub

Private Sub cboPS_Name_Change()
   txtPS_Pos.Text = cboPS_Name.Text2
End Sub

'######################## TAB #################################

Private Sub Set_TabMenu()
On Error GoTo ErrHandle

   With stbMainMenu
      Call .AddMenu(MENU_NAME_0)
      Call .AddMenu(MENU_NAME_1)

   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Set_TabMenu")
   err.Raise gErrhandler.LastErrNo, "Set_TabMenu", gErrhandler.LastErrMsg
End Sub

Private Sub SetTab()
On Error GoTo ErrHandle

   stbMainMenu.DrawImage

   stbMainMenu.Left = 60
   FrameTab(0).Top = 450
   FrameTab(0).Left = 60

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTab")
   err.Raise gErrhandler.LastErrNo, "SetTab", gErrhandler.LastErrMsg
End Sub

Private Sub stbMainMenu_Click(index As Integer)
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
        Exit Sub
    End If

   Dim iX As Integer
   For iX = 0 To 1
      FrameTab(iX).Visible = CBool(iX = index)
      FrameTab(iX).Left = 60
      FrameTab(iX).Top = 450
      FrameTab(iX).width = 11415
      FrameTab(iX).Height = 4965
   Next

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "stbMainMenu_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function CheckYear() As Boolean
   On Error GoTo ErrHandle
   Dim sData As String
   Dim sDetailThai As String
   Dim pSASD As Long
   Dim rcode As Long
   CheckYear = False

   If Trim$(txtYear.Text) = "" Then
      Call GetResMsg(ERR_CODE_DATA_NOT_NULL, "ประจำปีงบประมาณก่อน", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtYear.Locked = False
      txtYear.SetFocus
      GoTo BEFORE_EXIT
   Else
      If Not Validate_Year(txtYear, True) Then
         mLock.UnlockUI
         txtYear.SetFocus
         GoTo BEFORE_EXIT
      End If
      
      lYear = Trim$(txtYear.Text)
      pSASD = gSASc.SASDAlloc
      If Not modUtil.SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", lYear) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar(gSASc, pSASD, "ORG_LEVEL", gUser.Org_Level) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar(gSASc, pSASD, "ORG_TASK", gUser.ORG_TASK) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar(gSASc, pSASD, "ORG_CENTER", gUser.Org_Center) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar(gSASc, pSASD, "FLAG_YEARLY", "N") Then GoTo BEFORE_EXIT
      If Not modUtil.CallService(gSASc, "E5_CheckPlanRepairBetweenYear", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   sData = gSASc.SASDGetValue(rcode, RET_CODE)
   If val(sData) = RET_DATA_NOT_FOUND Or val(sData) = RET_INVALID_PRECONDITION Then
      sData = gSASc.SASDGetValue(rcode, RET_MSG)
      sDetailThai = gSASc.SASDGetValue(rcode, RET_MSG_TH)
      Call GetResMsg(0, sDetailThai, sData, vbCritical, MSG_TITLE_CRITICAL)
      mLock.UnlockUI
      txtYear.SetFocus
      GoTo BEFORE_EXIT
   End If
      lMax_Peraid = SASDGetValue(gSASc, rcode, "MAX_PERIOD")
   End If
CheckYear = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckYear")
   err.Raise gErrhandler.LastErrNo, "CheckYear", gErrhandler.LastErrMsg
End Function

Private Sub txtYear_Change()
On Error GoTo ErrHandle
      
   If mScreenMasterMode.Mode <> Ready Then GoTo BEFORE_EXIT
   Call SETUI
   Call ClearData_Detail
   Call Chk_Enable_Master(RET_DATA_NOT_FOUND)
   
   mScreenMasterMode.Mode = Initial
   
   If mCArray_Plan.ItemCount > 0 Then
      mCArray_Plan.Clear
      mCGridEx_Plan.Rebind
   End If
   Call bSetUI(mScreenMasterMode.Mode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim errcode As Long
   Dim mFlagYearly As String
   Dim sYear As String
   Dim sOrgId As String
   Dim sOrgCenter As String
   
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   If Not CheckKeyPress_Permission(cmdSearch.tag, KeyAscii) Then GoTo BEFORE_EXIT

   If bModeDaliy Then  ' ประจำปี
      mFlagYearly = "Y"
   Else
      GoTo BEFORE_EXIT
   End If
   
   sYear = Trim$(txtYear.Text)
   Call SplitOrg_Tag(sOrgId, sOrgCenter)
   If Not LoadData_Plan(errcode, mFlagYearly, sYear, sOrgId) Then
      If errcode = RET_DATA_NOT_FOUND And bModeDaliy Then
         mFlagYearly = "ไม่พบข้อมูล " & Replace(TITLE_NAME, "จัดทำ", "") & " " & sYear & " ต้องการเพิ่มข้อมูลใช่หรือไม่"
         If MsgBox(mFlagYearly, vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
         cmdAdd.Visible = True
      End If
      GoTo BEFORE_EXIT
   Else
      Call Chk_Enable_Master(errcode)
      Call FillData
   End If
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
