VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS801 
   Appearance      =   0  'Flat
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7245
   ClientLeft      =   465
   ClientTop       =   1350
   ClientWidth     =   14505
   LinkTopic       =   "Form1"
   ScaleHeight     =   7245
   ScaleWidth      =   14505
   ShowInTaskbar   =   0   'False
   Begin VB.Frame fraButtom 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "Frame4"
      Height          =   510
      Left            =   90
      TabIndex        =   43
      Top             =   6660
      Width           =   11445
      Begin VB.CommandButton cmdAdd 
         Caption         =   "เพิ่ม"
         Height          =   375
         Left            =   30
         TabIndex        =   24
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdEdit 
         Caption         =   "แก้ไข"
         Height          =   375
         Left            =   1440
         TabIndex        =   25
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "ลบ"
         Height          =   375
         Left            =   2880
         TabIndex        =   26
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdSave 
         Caption         =   "บันทึก"
         Height          =   375
         Left            =   8640
         TabIndex        =   29
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ยกเลิก"
         Height          =   375
         Left            =   10080
         TabIndex        =   30
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   375
         Left            =   4380
         TabIndex        =   27
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdPrint 
         Caption         =   "พิมพ์"
         Height          =   375
         Left            =   5850
         TabIndex        =   28
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "ออก"
         Height          =   375
         Left            =   10080
         TabIndex        =   31
         Top             =   45
         Width           =   1335
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6675
      Left            =   90
      TabIndex        =   0
      Top             =   -45
      Width           =   11550
      Begin EMS.ComboSelect cboCommitee3 
         Height          =   315
         Left            =   8955
         TabIndex        =   22
         Top             =   5550
         Width           =   2445
         _ExtentX        =   4313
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
      Begin EMS.ComboSelect cboCommitee2 
         Height          =   315
         Left            =   5640
         TabIndex        =   20
         Top             =   5550
         Width           =   2445
         _ExtentX        =   4313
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
      Begin EMS.ComboSelect cboCommitee1 
         Height          =   315
         Left            =   2310
         TabIndex        =   18
         Top             =   5550
         Width           =   2445
         _ExtentX        =   4313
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   285
         Left            =   9855
         TabIndex        =   16
         Top             =   5205
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   503
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   825
         Left            =   120
         TabIndex        =   51
         Top             =   105
         Width           =   11265
         Begin VB.OptionButton optBetweenYear 
            BackColor       =   &H00FFFFFF&
            Caption         =   "จำหน่าย ระหว่างปี"
            Height          =   240
            Left            =   5370
            TabIndex        =   5
            Top             =   555
            Width           =   2175
         End
         Begin VB.OptionButton optDailyYear 
            BackColor       =   &H00FFFFFF&
            Caption         =   "จำหน่าย ประจำปี"
            Height          =   240
            Left            =   3255
            TabIndex        =   4
            Top             =   555
            Value           =   -1  'True
            Width           =   1755
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   325
            Index           =   1
            Left            =   10830
            TabIndex        =   3
            TabStop         =   0   'False
            Top             =   80
            Width           =   375
         End
         Begin EMS.SmartTextBox txtDocNo1 
            Height          =   315
            Left            =   8685
            TabIndex        =   2
            Top             =   90
            Width           =   2115
            _ExtentX        =   3731
            _ExtentY        =   556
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
         Begin EMS.SmartTextBox txtYear 
            Height          =   315
            Left            =   4860
            TabIndex        =   1
            Top             =   150
            Width           =   690
            _ExtentX        =   1217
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
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่บันทึกข้อความ จน.1 "
            ForeColor       =   &H000000FF&
            Height          =   330
            Left            =   5625
            TabIndex        =   53
            Top             =   135
            Width           =   3000
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ประจำปีงบประมาณ "
            ForeColor       =   &H00C00000&
            Height          =   330
            Left            =   3225
            TabIndex        =   52
            Top             =   195
            Width           =   1530
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "รายการ"
         Height          =   4245
         Left            =   135
         TabIndex        =   42
         Top             =   945
         Width           =   11310
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   325
            Index           =   0
            Left            =   3060
            TabIndex        =   9
            TabStop         =   0   'False
            Top             =   3420
            Width           =   375
         End
         Begin MSMask.MaskEdBox MskMachine 
            Height          =   330
            Left            =   1755
            TabIndex        =   8
            Top             =   3420
            Width           =   1290
            _ExtentX        =   2275
            _ExtentY        =   582
            _Version        =   393216
            MaxLength       =   12
            Mask            =   "##-####-##-#"
            PromptChar      =   "_"
         End
         Begin VB.CommandButton cmdAddDetail 
            Caption         =   "เพิ่มรายการ"
            Height          =   315
            Left            =   9960
            TabIndex        =   13
            Top             =   3000
            Width           =   1185
         End
         Begin VB.CommandButton cmdList 
            Caption         =   "แสดงรายการเครื่องจักรกล ที่ควรจำหน่าย ประจำปีฯ"
            Height          =   360
            Left            =   105
            TabIndex        =   7
            Top             =   2970
            Width           =   4395
         End
         Begin VB.CommandButton cmdDeleteDetail 
            Caption         =   "ลบรายการ"
            Height          =   315
            Left            =   9960
            TabIndex        =   15
            Top             =   3810
            Width           =   1185
         End
         Begin VB.CommandButton cmdEditDetail 
            Caption         =   "แก้ไขรายการ"
            Height          =   315
            Left            =   9960
            TabIndex        =   14
            Top             =   3405
            Width           =   1185
         End
         Begin GridEX20.GridEX grdEX 
            Height          =   2805
            Left            =   105
            TabIndex        =   6
            Top             =   150
            Width           =   11040
            _ExtentX        =   19473
            _ExtentY        =   4948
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
            FormatStylesCount=   6
            FormatStyle(1)  =   "frmEMSS801.frx":0000
            FormatStyle(2)  =   "frmEMSS801.frx":015C
            FormatStyle(3)  =   "frmEMSS801.frx":020C
            FormatStyle(4)  =   "frmEMSS801.frx":02C0
            FormatStyle(5)  =   "frmEMSS801.frx":0398
            FormatStyle(6)  =   "frmEMSS801.frx":0450
            ImageCount      =   0
            PrinterProperties=   "frmEMSS801.frx":0530
         End
         Begin EMS.SmartTextBox txtMachineDesc 
            Height          =   315
            Left            =   3450
            TabIndex        =   10
            TabStop         =   0   'False
            Top             =   3420
            Width           =   3345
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
         Begin EMS.SmartTextBox txtPrice 
            Height          =   315
            Left            =   8205
            TabIndex        =   11
            TabStop         =   0   'False
            Top             =   3420
            Width           =   1365
            _ExtentX        =   2408
            _ExtentY        =   556
            Alignment       =   1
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
         Begin EMS.SmartTextBox txtMark 
            Height          =   315
            Left            =   1755
            TabIndex        =   12
            Top             =   3810
            Width           =   7815
            _ExtentX        =   13785
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   250
            ScrollBars      =   0
            TabOnEnter      =   -1  'True
            Text            =   ""
            Id              =   ""
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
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
            BackStyle       =   0  'Transparent
            Caption         =   "บาท "
            ForeColor       =   &H00000000&
            Height          =   300
            Left            =   9555
            TabIndex        =   54
            Top             =   3465
            Width           =   390
         End
         Begin VB.Label Label14 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเหตุ "
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   -90
            TabIndex        =   50
            Top             =   3810
            Width           =   1860
         End
         Begin VB.Label Label13 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ราคาซื้อหรือได้มา "
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   6885
            TabIndex        =   49
            Top             =   3465
            Width           =   1305
         End
         Begin VB.Label Label12 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเลขเครื่องจักรกล "
            ForeColor       =   &H00C00000&
            Height          =   330
            Left            =   -90
            TabIndex        =   48
            Top             =   3495
            Width           =   1860
         End
         Begin VB.Shape Shape1 
            BackColor       =   &H00000000&
            BackStyle       =   1  'Opaque
            BorderColor     =   &H00000000&
            FillColor       =   &H00F6CB8E&
            FillStyle       =   0  'Solid
            Height          =   4125
            Left            =   0
            Top             =   60
            Width           =   11265
         End
      End
      Begin VB.Frame fraUserDate 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   330
         Left            =   135
         TabIndex        =   33
         Top             =   6300
         Width           =   11310
         Begin EMS.SmartTextBox txtUsrDate 
            Height          =   315
            Left            =   3960
            TabIndex        =   34
            Top             =   -30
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
            Text            =   ""
            Id              =   ""
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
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
            TabIndex        =   35
            Top             =   -30
            Width           =   1590
            _ExtentX        =   2805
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
            Id              =   ""
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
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
            TabIndex        =   36
            Top             =   -30
            Width           =   1680
            _ExtentX        =   2963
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
            Id              =   ""
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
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
            TabIndex        =   37
            Top             =   -30
            Width           =   1680
            _ExtentX        =   2963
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
            Id              =   ""
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin VB.Label Label8 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง "
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   2790
            TabIndex        =   41
            Top             =   15
            Width           =   1140
         End
         Begin VB.Label Label9 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง "
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   0
            TabIndex        =   40
            Top             =   15
            Width           =   1050
         End
         Begin VB.Label Label10 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้แก้ไข "
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   5625
            TabIndex        =   39
            Top             =   15
            Width           =   1050
         End
         Begin VB.Label Label11 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่แก้ไข "
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   8280
            TabIndex        =   38
            Top             =   15
            Width           =   1365
         End
      End
      Begin VB.CommandButton cmdCalen 
         Height          =   315
         Left            =   11025
         Picture         =   "frmEMSS801.frx":0708
         Style           =   1  'Graphical
         TabIndex        =   17
         TabStop         =   0   'False
         Top             =   5190
         Width           =   375
      End
      Begin EMS.SmartTextBox txtPosition_1 
         Height          =   315
         Left            =   2310
         TabIndex        =   19
         Top             =   5910
         Width           =   2445
         _ExtentX        =   4313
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
      Begin EMS.SmartTextBox txtPosition_2 
         Height          =   315
         Left            =   5640
         TabIndex        =   21
         Top             =   5910
         Width           =   2445
         _ExtentX        =   4313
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
      Begin EMS.SmartTextBox txtPosition_3 
         Height          =   315
         Left            =   8955
         TabIndex        =   23
         Top             =   5910
         Width           =   2445
         _ExtentX        =   4313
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
      Begin VB.Label Label18 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่ง "
         ForeColor       =   &H00C00000&
         Height          =   330
         Left            =   4560
         TabIndex        =   57
         Top             =   5940
         Width           =   1050
      End
      Begin VB.Label Label17 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่ง "
         ForeColor       =   &H00C00000&
         Height          =   330
         Left            =   7890
         TabIndex        =   56
         Top             =   5940
         Width           =   1050
      End
      Begin VB.Label Label16 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่ง"
         ForeColor       =   &H00C00000&
         Height          =   330
         Left            =   1200
         TabIndex        =   55
         Top             =   5940
         Width           =   1050
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "กรรมการ "
         ForeColor       =   &H00C00000&
         Height          =   195
         Left            =   7065
         TabIndex        =   47
         Top             =   5580
         Width           =   1860
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "กรรมการ "
         ForeColor       =   &H00C00000&
         Height          =   330
         Left            =   4560
         TabIndex        =   46
         Top             =   5580
         Width           =   1050
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "พัสดุประจำปี หรือที่แต่งตั้งขึ้น "
         ForeColor       =   &H00C00000&
         Height          =   330
         Left            =   -345
         TabIndex        =   45
         Top             =   5640
         Width           =   2625
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ประธานคณะกรรมการตรวจสอบ"
         ForeColor       =   &H00C00000&
         Height          =   330
         Left            =   45
         TabIndex        =   44
         Top             =   5400
         Width           =   2220
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่จัดทำ "
         ForeColor       =   &H00C00000&
         Height          =   330
         Left            =   7965
         TabIndex        =   32
         Top             =   5250
         Width           =   1860
      End
      Begin VB.Shape Shape2 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   1  'Opaque
         BorderStyle     =   0  'Transparent
         Height          =   1005
         Left            =   135
         Top             =   5115
         Width           =   11310
      End
   End
End
Attribute VB_Name = "frmEMSS801"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS801"
Private Const SCREEN_ID = "EMSS801"
Private Const TITLE_NAME = "บัญชีเครื่องจักรกลที่ควรจำหน่าย (จน.1)"

Private mCArray As CgrdArray
Private mCGridEx As CGridEX
Private Const CN_ERR_JN1_YEAR = "ไม่สามารถเพิ่ม จน. 1 ได้เนื่องจากสิ้นสุดจัดทำ จน. 1 ประจำปีงบประมาณ "
Private Const CN_ERR_OUT_YEAR = "ไม่สามารถเพิ่ม บัญชีเครื่องจักรกลที่ควรจำหน่าย ได้เนื่องจากสิ้นสุดจัดทำบัญชีเครื่องจักรกลที่ควรจำหน่าย ประจำปีงบประมาณ "
Private Const CONST_COL_COUNT = 11
Private Const CONST_NO = 0
Private Const CONST_DOH_NO = 1
Private Const CONST_EQUIP_NAME = 2
Private Const CONST_EQUIP_AUDIT_NAME = 3
Private Const CONST_UNIT_PRICE = 4
Private Const CONST_MARK = 5
Private Const CONST_DOC_NO2 = 6
Private Const CONST_DOH_ID = 7
Private Const CONST_JN1_D_ID = 8
Private Const CONST_FLAG_EQUIP_AUDIT = 9
Private Const CONST_EQ_DOH_NO = 10

Private mIn_Out As String
Private Const CONST_Y = "Y"
Private Const CONST_N = "N"
Private sDOH_ID_ALL As String
Private Type TypeMode
   Mode As Enum_ScrMode
End Type

Private mScreenMasterMode As TypeMode
Private mScreenDetailMode As TypeMode

Private mServiceName As String
Private mEDocNo As String
Private mOBJECT_CODE As String
Private mblnCancelQuestion As Boolean

Public Property Let gOBJECT_CODE(pData As String)
      mOBJECT_CODE = pData
End Property

Public Property Let pIn_Out(pData As String)
   mIn_Out = pData
End Property

Private Sub cboCommitee1_Change()
   txtPosition_1.Text = cboCommitee1.Text2
End Sub

Private Sub cboCommitee1_Click()
   txtPosition_1.Text = cboCommitee1.Text2
End Sub

Private Sub cboCommitee2_Change()
   txtPosition_2.Text = cboCommitee2.Text2
End Sub

Private Sub cboCommitee2_Click()
   txtPosition_2.Text = cboCommitee2.Text2
End Sub

Private Sub cboCommitee3_Change()
   txtPosition_3.Text = cboCommitee3.Text2
End Sub

Private Sub cboCommitee3_Click()
   txtPosition_3.Text = cboCommitee3.Text2
End Sub

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
Dim flag As Boolean
If Not mLock.LockUI Then
      Exit Sub
   End If
   flag = False
   If grdEX.Rowcount = 0 Then
'      If Not CheckYear Then GoTo BEFORE_EXIT
   Else
      If MsgBox(GetMsg(Edit_Data_Confirm, "ปีงบประมาณ"), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbYes Then
         flag = True
      Else
         If Not flag Then GoTo BEFORE_EXIT
      End If
   End If
   
   mScreenMasterMode.Mode = Add
   mScreenDetailMode.Mode = Initial
   Call bSetUI(mScreenMasterMode.Mode)
   Call mCArray.Clear
   Call mCGridEx.DataClear
   Call mCGridEx.Rebind
   mLock.UnlockUI
   mblnCancelQuestion = True
   optDailyYear.value = True
   mblnCancelQuestion = False
   cmdList.enabled = True
   cmdAddDetail.enabled = False
   If txtDocNo1.enabled Then txtDocNo1.SetFocus
   If flag Then
      If Not mLock Is Nothing Then mLock.UnlockUI
      txtYear.Locked = False
      txtYear.TabStop = True
      txtYear.Text = ""
      txtYear.tag = ""
      txtYear.SetFocus
   End If
   
   mCArray.Clear
   mCGridEx.Rebind
   cmdList.Caption = "แสดงรายการเครื่องจักรกล ที่ควรจำหน่าย ประจำปีฯ"
   cmdEditDetail.Caption = "แก้ไขรายการ"
   cmdDeleteDetail.Caption = "ลบรายการ"
   Call ClearData_Detail
   Call FillData
   mScreenDetailMode.Mode = Initial
   cmdSave.enabled = True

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

Private Function Validate_Master() As Boolean
On Error GoTo ErrHandle

Dim cls As clsValidateCboOfficer
Set cls = New clsValidateCboOfficer
Validate_Master = False
If Trim$(txtDocNo1.Text) = "" Then
   If gCurrBudgetEquipType = gConst_IN_BUDGET Then
      Call GetResMsg(0, GetMsg(Missing_Data, "เลขที่บัญชีเครื่องจักรกลที่ควรจำหน่าย"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   Else
      Call GetResMsg(0, GetMsg(Missing_Data, "เลขที่บันทึกข้อความ จน.1"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   End If
   mLock.UnlockUI
   txtDocNo1.SetFocus
   GoTo BEFORE_EXIT
End If

  
If mScreenMasterMode.Mode = Add Then
   If Not Validate_Year(txtYear, True) Then
      mLock.UnlockUI
      txtYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not optDailyYear.value And Not optBetweenYear.value Then
      Call GetResMsg(0, GetMsg(Reguire_optionButton, "จำหน่าย"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If optDailyYear.enabled Then optDailyYear.SetFocus
      GoTo BEFORE_EXIT
   End If
End If

If Not CheckDataInGrid Then GoTo BEFORE_EXIT

 If mskDate.Text = "__/__/____" Then
   Call GetResMsg(0, GetMsg(Missing_Data, "วันที่จัดทำ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   mskDate.SetFocus
   GoTo BEFORE_EXIT
Else
   If Not Validate_Date_MaskEd(mskDate, "วันที่จัดทำ", True) Then
      mLock.UnlockUI
      mskDate.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date_InBudgetYear(mskDate, txtYear.Text) Then
      mLock.UnlockUI
      mskDate.SetFocus
      GoTo BEFORE_EXIT
   End If
End If

If Trim$(cboCommitee1.Text) = "" Then
   Call GetResMsg(0, GetMsg(Missing_Data, " ประธานกรรมการ ตรวจสอบ" & vbNewLine & " พัสดุประจำปีหรือที่แต่งตั้งขึ้น"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   If cboCommitee1.enabled Then
      cboCommitee1.SetFocus
   Else
      cboCommitee1.enabled = True
      cboCommitee1.SetFocus
   End If
   GoTo BEFORE_EXIT
End If

If Trim$(txtPosition_1.Text) = "" Then
   Call GetResMsg(0, GetMsg(Missing_Data, " ตำแหน่งประธานกรรมการ ตรวจสอบ " & vbNewLine & "พัสดุประจำปีหรือที่แต่งตั้งขึ้น"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   If txtPosition_1.enabled Then
      txtPosition_1.SetFocus
   Else
      txtPosition_1.enabled = True
      txtPosition_1.SetFocus
   End If
   GoTo BEFORE_EXIT
End If

If Trim$(cboCommitee2.Text) = "" Then
   Call GetResMsg(0, GetMsg(Missing_Data, "กรรมการ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   If cboCommitee2.enabled Then
      cboCommitee2.SetFocus
   Else
      cboCommitee2.enabled = True
      cboCommitee2.SetFocus
   End If
   GoTo BEFORE_EXIT
End If

If Trim$(txtPosition_2.Text) = "" Then
   Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่งกรรมการ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   If txtPosition_2.enabled Then
      txtPosition_2.SetFocus
   Else
      txtPosition_2.enabled = True
      txtPosition_2.SetFocus
   End If
   GoTo BEFORE_EXIT
End If

If Trim$(cboCommitee3.Text) = "" Then
   Call GetResMsg(0, GetMsg(Missing_Data, "กรรมการ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   If cboCommitee3.enabled Then
      cboCommitee3.SetFocus
   Else
      cboCommitee3.enabled = True
      cboCommitee3.SetFocus
   End If

   GoTo BEFORE_EXIT
End If

If Trim$(cboCommitee1.Text) = Trim$(cboCommitee2.Text) Then
   Call GetResMsg(0, "ข้อมูลไม่ถูกต้องชื่อประธาน และ กรรมการซ้ำ", , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   If cboCommitee2.enabled Then
      cboCommitee2.SetFocus
   Else
      cboCommitee2.enabled = True
      cboCommitee2.SetFocus
   End If
   GoTo BEFORE_EXIT
End If

If Trim$(cboCommitee1.Text) = Trim$(cboCommitee3.Text) Then
   Call GetResMsg(0, "ข้อมูลไม่ถูกต้องชื่อประธาน และ กรรมการซ้ำ", , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   If cboCommitee3.enabled Then
      cboCommitee3.SetFocus
   Else
      cboCommitee3.enabled = True
      cboCommitee3.SetFocus
   End If
   GoTo BEFORE_EXIT
End If

If Trim$(cboCommitee2.Text) = Trim$(cboCommitee3.Text) Then
   Call GetResMsg(0, "ข้อมูลไม่ถูกต้องชื่อกรรมการซ้ำ", , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   If cboCommitee2.enabled Then
      cboCommitee2.SetFocus
   Else
      cboCommitee2.enabled = True
      cboCommitee2.SetFocus
   End If
   GoTo BEFORE_EXIT
End If

If Trim$(txtPosition_3.Text) = "" Then
   Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่งกรรมการ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   If txtPosition_3.enabled Then
      txtPosition_3.SetFocus
   Else
      txtPosition_3.enabled = True
      txtPosition_3.SetFocus
   End If
   GoTo BEFORE_EXIT
End If

Call cls.AddCombo(cboCommitee1)
Call cls.AddCombo(cboCommitee2)
Call cls.AddCombo(cboCommitee3)
If Not cls.Validate Then
   Validate_Master = False
   GoTo BEFORE_EXIT
End If
   
Validate_Master = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Master")
   Err.Raise gErrhandler.LastErrNo, "Validate_Master", gErrhandler.LastErrMsg
End Function

Private Function CheckDataInGrid() As Boolean
On Error GoTo ErrHandle
Dim i As Long

CheckDataInGrid = False

If mScreenMasterMode.Mode = Add Then 'Case Add

   If mCArray.ItemCount < 1 Then
      Call GetResMsg(0, GetMsg(Require_Data_InGrid, "เครื่องจักรกล"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If grdEX.enabled Then grdEX.SetFocus
      GoTo BEFORE_EXIT
   End If
   
Else  ' Case  Update

   If mCArray.ItemCount < 1 Then
      Call GetResMsg(0, GetMsg(Require_Data_InGrid, "เครื่องจักรกล"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If grdEX.enabled Then grdEX.SetFocus
      GoTo BEFORE_EXIT
   End If
   
End If

CheckDataInGrid = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckDataInGrid")
   Err.Raise gErrhandler.LastErrNo, "CheckDataInGrid", gErrhandler.LastErrMsg
End Function

Private Function Validate_Detail(ByVal blncmdAdd As Boolean) As Boolean
On Error GoTo ErrHandle
Validate_Detail = False
 Dim sFormat As String
    
If Not Validate_MskMachine(MskMachine, True, "หมายเลขเครื่องจักรกล") Then
   mLock.UnlockUI
   If MskMachine.enabled Then MskMachine.SetFocus
   GoTo BEFORE_EXIT
Else
   If blncmdAdd Then
      If Not CheckYear Then GoTo BEFORE_EXIT
      If Not GetMachine_No Then
         mLock.UnlockUI
         If MskMachine.enabled Then MskMachine.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
End If

If blncmdAdd Then
   If mCArray.FindItem(CONST_DOH_NO, Trim$(MskMachine.Text)) <> 0 Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, "หมายเลขเครื่องจักรกล"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If MskMachine.enabled Then MskMachine.SetFocus
      GoTo BEFORE_EXIT
   End If
Else
   If Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_DOH_NO)) <> Trim$(MskMachine.Text) Then
      Call GetResMsg(0, GetMsg(edit_Data_Fail, "หมายเลขเครื่องจักรกลเปลี่ยน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
End If


Validate_Detail = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Detail")
   Err.Raise gErrhandler.LastErrNo, "Validate_Detail", gErrhandler.LastErrMsg
End Function

Private Sub cmdAddDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
 mScreenDetailMode.Mode = Add
 Call ClearData_Detail
 Call Case_AddData
 Call Lock_ForEdit(True)
 'cmdSave.Enabled = False
 'cmdCancel.Enabled = False
 mLock.UnlockUI
 If MskMachine.enabled Then MskMachine.SetFocus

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

Private Sub Case_AddData()
On Error GoTo ErrHandle
   cmdAddDetail.enabled = False
   cmdEditDetail.enabled = True
   If optBetweenYear.value Then
      cmdDeleteDetail.enabled = True
      cmdFind(0).enabled = True
      cmdEditDetail.Caption = "บันทึกรายการ"
      cmdDeleteDetail.Caption = "ยกเลิกรายการ"
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Case_AddData")
   Err.Raise gErrhandler.LastErrNo, "Case_AddData", gErrhandler.LastErrMsg
End Sub

Private Sub ClearData_Detail()
On Error GoTo ErrHandle

If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
   MskMachine.Text = gConstMachineFormat9
Else ' นอกเงินทุน
   MskMachine.Text = gConstMachineFormat8
End If
MskMachine.tag = ""
txtMachineDesc.Text = ""
txtPrice.Text = ""
txtMark.Text = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearData_Detail")
   Err.Raise gErrhandler.LastErrNo, "ClearData_Detail", gErrhandler.LastErrMsg
End Sub

Private Sub Add_Data_To_Grid(ByVal blnAdd As Boolean)
On Error GoTo ErrHandle
Dim iRow As Long
Dim pData(CONST_COL_COUNT - 1) As String

   pData(CONST_DOH_NO) = MskMachine.Text
   pData(CONST_EQUIP_NAME) = Trim$(txtMachineDesc.Text)
   pData(CONST_UNIT_PRICE) = Trim$(txtPrice.Text)
   pData(CONST_MARK) = Trim$(txtMark.Text)
   pData(CONST_DOH_ID) = Trim$(MskMachine.tag)


If blnAdd Then
   pData(CONST_NO) = grdEX.ItemCount + 1
   pData(CONST_DOC_NO2) = ""
   pData(CONST_JN1_D_ID) = ""
   pData(CONST_EQUIP_AUDIT_NAME) = ""
   pData(CONST_FLAG_EQUIP_AUDIT) = "N"
   mCArray.Add pData
   mCGridEx.Rebind
   grdEX.Row = grdEX.ItemCount
   
Else
   iRow = grdEX.Row
   mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_DOH_NO) = pData(CONST_DOH_NO)
   mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_EQUIP_NAME) = pData(CONST_EQUIP_NAME)
   mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_UNIT_PRICE) = pData(CONST_UNIT_PRICE)
   mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_MARK) = pData(CONST_MARK)
   mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_DOH_ID) = pData(CONST_DOH_ID)
   mCGridEx.Rebind
   grdEX.Row = iRow
End If


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Add_Data_To_Grid")
   Err.Raise gErrhandler.LastErrNo, "Add_Data_To_Grid", gErrhandler.LastErrMsg
End Sub


Private Sub cmdCalen_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
Call ClickCalendar(mskDate)
If Not mLock Is Nothing Then mLock.UnlockUI
If mskDate.enabled Then mskDate.SetFocus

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

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
'   txtYear.Locked = False
   Dim blnEdit As Boolean
   Dim ErrCode As Long
   If mScreenMasterMode.Mode = Edit Then blnEdit = True Else blnEdit = False
   mScreenMasterMode.Mode = Initial
   Call bSetUI(Initial)
   cmdEditDetail.Caption = "แก้ไขรายการ"
   cmdDeleteDetail.Caption = "ลบรายการ"
   Call mCArray.Clear
   Call mCGridEx.DataClear
   Call mCGridEx.Rebind
   If blnEdit Then
      txtDocNo1.Text = mEDocNo
      If Not LoadData(ErrCode, "E", mEDocNo) Then GoTo BEFORE_EXIT
      Call Chk_Enable_Master(ErrCode)
      Call FillData
   Else
      txtYear.Text = ""
      txtDocNo1.Text = ""
   End If
   mLock.UnlockUI
   txtYear.Locked = False
   If txtYear.enabled Then txtYear.SetFocus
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

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
If gCurrBudgetEquipType = gConst_IN_BUDGET Then
   If MsgBox(GetMsg(Delete_Data_Confirm, "บัญชีเครื่องจักรกลที่ควรจำหน่าย"), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
Else
   If MsgBox(GetMsg(Delete_Data_Confirm, TITLE_NAME), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
End If
   
If Not Delete_ToDB Then GoTo BEFORE_EXIT
mScreenMasterMode.Mode = Initial
mScreenDetailMode.Mode = Initial
Call bSetUI(mScreenMasterMode.Mode)
Call mCArray.Clear
Call mCGridEx.DataClear
Call mCGridEx.Rebind
txtDocNo1.Text = ""
mLock.UnlockUI
If txtDocNo1.enabled Then txtDocNo1.SetFocus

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

Private Sub ListOrderSeq()
On Error GoTo ErrHandle
Dim i As Long

For i = 1 To mCArray.ItemCount
   mCArray.data(i, CONST_NO) = i
Next

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ListOrderSeq")
   Err.Raise gErrhandler.LastErrNo, "ListOrderSeq", gErrhandler.LastErrMsg
End Sub

Private Sub cmdDeleteDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Dim iRow As Long

'************** Mode add **********
If mScreenDetailMode.Mode = Add Then
   cmdEditDetail.Caption = "แก้ไขรายการ"
   cmdDeleteDetail.Caption = "ลบรายการ"
   Call ClearData_Detail
   Call FillData
   mScreenDetailMode.Mode = Initial
   cmdSave.enabled = True
   cmdCancel.enabled = True
   mLock.UnlockUI
   If MskMachine.enabled Then MskMachine.SetFocus
   GoTo BEFORE_EXIT
End If

'************** Mode Delete **********
If grdEX.Row > 0 Then
   If mCArray.ItemCount > 0 Then
      iRow = grdEX.Row
      If MsgBox(GetMsg(Delete_Data_Confirm, "เครื่องจักรกล"), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
         mCArray.Remove grdEX.RowIndex(grdEX.Row)
         Call ListOrderSeq
         mCGridEx.Rebind
         If grdEX.ItemCount <> 0 Then
           grdEX.Row = iRow
         End If
         Call Chk_Enable_Cmd_Detail
         Call FillData
   End If
End If

If mScreenMasterMode.Mode = Add Or mScreenMasterMode.Mode = Edit Then
   If grdEX.Rowcount > 0 Then
        cboCommitee1.Locked = False
        cboCommitee2.Locked = False
        cboCommitee3.Locked = False
     End If
Else
   cboCommitee1.Locked = True
   cboCommitee2.Locked = True
   cboCommitee3.Locked = True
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

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   mScreenMasterMode.Mode = Edit
   mScreenDetailMode.Mode = Initial
   Call bSetUI(mScreenMasterMode.Mode)
   Call Chk_Enable_Cmd_Detail
   Call FillData
   mEDocNo = Trim$(txtDocNo1.Text)
   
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
'************** Mode add **********
If mScreenDetailMode.Mode = Add Then
   If Not Validate_Detail(True) Then GoTo BEFORE_EXIT
   Call Add_Data_To_Grid(True)
   Call ClearData_Detail
   mLock.UnlockUI
   If MskMachine.enabled Then MskMachine.SetFocus
   GoTo BEFORE_EXIT
End If

'************** Mode Edit **********
If Not Validate_Detail(False) Then GoTo BEFORE_EXIT
Call Add_Data_To_Grid(False)

If mScreenMasterMode.Mode = Add Or mScreenMasterMode.Mode = Edit Then
   If grdEX.Rowcount > 0 Then
        cboCommitee1.Locked = False
        cboCommitee2.Locked = False
        cboCommitee3.Locked = False
     End If
Else
   cboCommitee1.Locked = True
   cboCommitee2.Locked = True
   cboCommitee3.Locked = True
End If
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

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

    Unload frmEMSS801

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFind_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Index = 1 Then
      Call ShowPopUpDocNo
   ElseIf Index = 0 Then
     If Not CheckYear Then GoTo BEFORE_EXIT
     Call ShowPopUpMachine
      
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
Dim frm As frmEMSS821
Dim sMachine As String
Set frm = New frmEMSS821
frm.gCase = gConstCaseJN1
If optBetweenYear.value = True Then
   frm.gBUDGET_YEAR = val(Trim$(txtYear.Text)) + 1
Else
   frm.gBUDGET_YEAR = Trim$(txtYear.Text)
End If
Load frm
frm.show vbModal
If frm.gConfirm Then
   sMachine = frm.gDOH_NO
   Unload frm
   mLock.UnlockUI
   MskMachine.Text = sMachine
   If MskMachine.enabled Then MskMachine.SetFocus
   SendKeys "{ENTER}"
Else
   Unload frm
End If


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpMachine")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpMachine", gErrhandler.LastErrMsg
End Sub

Private Sub ShowPopUpDocNo()
On Error GoTo ErrHandle

Dim sJN_ID As String, sDoc_Date As String
Dim sDOC_NO As String
Dim ErrCode As Long
Dim FrmPopUp As frmEMSS820

Set FrmPopUp = New frmEMSS820
    FrmPopUp.gCase = gConstCaseJN1
    FrmPopUp.gService_Type = "JN1"
Load FrmPopUp

FrmPopUp.show vbModal
If FrmPopUp.gConfirm Then
   sJN_ID = FrmPopUp.gJN_ID
   sDOC_NO = FrmPopUp.gDocNo1
   sDoc_Date = FrmPopUp.gDocDate
   Unload FrmPopUp
   Me.MousePointer = 11
   Screen.MousePointer = 11
   Call bSetUI(mScreenMasterMode.Mode)
   txtDocNo1.Text = sDOC_NO
   If Not LoadData(ErrCode, "S", sJN_ID) Then GoTo BEFORE_EXIT
   Call Chk_Enable_Master(ErrCode)
   Call FillData
Else
   Unload FrmPopUp
End If




BEFORE_EXIT:
   Me.MousePointer = 0
   Screen.MousePointer = 0
   Exit Sub
ErrHandle:
   Me.MousePointer = 0
   Screen.MousePointer = 0
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpDocNo")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpDocNo", gErrhandler.LastErrMsg
End Sub

Private Sub FillData()
On Error GoTo ErrHandle
Dim sMachine As String, sMachineID As String
If mCArray.ItemCount > 0 Then
     sMachine = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_DOH_NO))
     sMachineID = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_DOH_ID))
     If sMachine <> "" Then
         MskMachine.Text = sMachine
         MskMachine.tag = sMachineID
     End If
     txtMachineDesc.Text = mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_EQUIP_NAME)
     txtPrice.Text = Format_Number(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_UNIT_PRICE), 2, True)
     txtMark.Text = mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_MARK)
     If mScreenMasterMode.Mode <> Initial Then
         Call Lock_ForEdit(False)
         If Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_DOC_NO2)) <> "" Then
         
             If optBetweenYear.value Then
               cmdAddDetail.enabled = True
             End If
             cmdDeleteDetail.enabled = False
             cmdEditDetail.enabled = False
             
         ElseIf Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_DOC_NO2)) = "" And _
            Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_FLAG_EQUIP_AUDIT)) = "Y" Then
            
            If optBetweenYear.value Then
               cmdAddDetail.enabled = True
            End If
            cmdEditDetail.enabled = True
'            cmdDeleteDetail.Enabled = False
            cmdDeleteDetail.enabled = True
            txtMark.Locked = False
            txtMark.TabStop = True
            
         Else
         
            If optBetweenYear.value Then
               cmdAddDetail.enabled = True
            End If
            cmdEditDetail.enabled = True
            cmdDeleteDetail.enabled = True
            txtMark.Locked = False
            txtMark.TabStop = True
            
         End If
         
     End If
     
   If optDailyYear.value Then
      cmdDeleteDetail.enabled = False
   End If
Else
     Call Lock_ForEdit(False)
     Call ClearData_Detail
     If mScreenMasterMode.Mode <> Initial Then
         If optBetweenYear.value Then
            cmdAddDetail.enabled = True
         End If
         cmdDeleteDetail.enabled = False
         cmdEditDetail.enabled = False
         cmdFind(0).enabled = False
     End If
       
   If optDailyYear.value Then
      cmdDeleteDetail.enabled = False
   End If
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData")
   Err.Raise gErrhandler.LastErrNo, "FillData", gErrhandler.LastErrMsg
End Sub


Private Sub Lock_ForEdit(blnLock As Boolean)
On Error GoTo ErrHandle

If Not blnLock Then
   MskMachine.enabled = False
   cmdFind(0).enabled = False
   txtMark.Locked = True
   txtMark.TabStop = False
Else
   MskMachine.enabled = True
   cmdFind(0).enabled = True
   txtMark.Locked = False
   txtMark.TabStop = True
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Lock_ForEdit")
   Err.Raise gErrhandler.LastErrNo, "Lock_ForEdit", gErrhandler.LastErrMsg
End Sub

Private Function CheckYear() As Boolean
   On Error GoTo ErrHandle
   Dim lBUDGET_YEAR As String
   Dim lBEGIN_FLAG As String
   Dim sYear As String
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
      
      sYear = Trim$(txtYear.Text)
      pSASD = gSaSc.SASDAlloc
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sYear) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
      If Not modUtil.CallService(gSaSc, "E8_GetBeginJN1", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDShow_Return_Get(gSaSc, rcode) Then
         mLock.UnlockUI
         txtYear.SetFocus
         GoTo BEFORE_EXIT
      End If
      
      lBUDGET_YEAR = SASDGetValue(gSaSc, rcode, "BUDGET_YEAR")
      lBEGIN_FLAG = SASDGetValue(gSaSc, rcode, "BEGIN_FLAG")
   
      If Not StrComp(Trim(lBEGIN_FLAG), CONST_Y) = 0 Then
         If gCurrBudgetEquipType = gConst_IN_BUDGET Then
            Call MsgBox(CN_ERR_OUT_YEAR & sYear, vbExclamation, MSG_TITLE_EXCLAMATION)
         Else
            Call MsgBox(CN_ERR_JN1_YEAR & sYear, vbExclamation, MSG_TITLE_EXCLAMATION)
         End If
         txtYear.Locked = False
         GoTo BEFORE_EXIT
      End If
      
   End If
   
CheckYear = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckYear")
   Err.Raise gErrhandler.LastErrNo, "CheckYear", gErrhandler.LastErrMsg
End Function

Public Sub cmdList_Click()
   On Error GoTo ErrHandle
      If Not mLock.LockUI Then
         Exit Sub
      End If
   Dim ErrCode As Long
   If Not CheckYear Then GoTo BEFORE_EXIT
   If Not LoadData_Audit(ErrCode) Then GoTo BEFORE_EXIT
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdList_Click")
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
   Dim mClsReport As clsReport
   Dim sDateTime As String
   Dim sOrg_name As String
 sDateTime = GetServerUserDate
 sOrg_name = gUser.Org_Name & " " & gUser.Parent_Org_Name
 sOrg_name = sOrg_name & " (" & gUser.Org_Code & "-" & gUser.Org_SubCode & ")"

 Set mClsReport = New ClsRptEMSF801_1
 
'#############  Load Form Preview ################
   Load frmPreview
   Set mClsReport.CGridArray = mCArray
   Set mClsReport.VSPrinter = frmPreview.mSVSP
   
   
   Call mClsReport.AddParam(sDateTime, "DATETIME")
   Call mClsReport.AddParam(sOrg_name, "ORG_NAME")
   Call mClsReport.AddParam(Trim$(txtDocNo1.Text), "DOC_NO")
   Call mClsReport.AddParam(mskDate.Text, "DOC_DATE")
   Call mClsReport.AddParam(Trim$(cboCommitee1.Text), "COMMITTE_1")
   Call mClsReport.AddParam(Trim$(cboCommitee2.Text), "COMMITTE_2")
   Call mClsReport.AddParam(Trim$(cboCommitee3.Text), "COMMITTE_3")
   Call mClsReport.AddParam(Trim$(txtPosition_1.Text), "POSITION_1")
   Call mClsReport.AddParam(Trim$(txtPosition_2.Text), "POSITION_2")
   Call mClsReport.AddParam(Trim$(txtPosition_3.Text), "POSITION_3")
   
   
   
'############# Preview Report ################
   If Not mClsReport.Previews(ErrCode) Then GoTo BEFORE_EXIT
'############# Show Report ################
   Call Openform_Child(frmPreview, frmMain.hwnd, True)

BEFORE_EXIT:
   If Not mClsReport Is Nothing Then Set mClsReport = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mClsReport Is Nothing Then Set mClsReport = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrint_Click")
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
Dim ErrCode As Long
If Not CheckYear Then GoTo BEFORE_EXIT
If Not Validate_Master Then GoTo BEFORE_EXIT
sDocNo = Trim$(txtDocNo1.Text)
If mScreenMasterMode.Mode = Add Then
   If Not Insert_ToDB Then GoTo BEFORE_EXIT
Else
   If Not Update_ToDB Then GoTo BEFORE_EXIT
End If

mScreenMasterMode.Mode = Initial
Call bSetUI(mScreenMasterMode.Mode)
cmdEditDetail.Caption = "แก้ไขรายการ"
cmdDeleteDetail.Caption = "ลบรายการ"
Call mCArray.Clear
Call mCGridEx.DataClear
Call mCGridEx.Rebind
txtDocNo1.Text = sDocNo
If Not LoadData(ErrCode, "E", sDocNo) Then GoTo BEFORE_EXIT
Call Chk_Enable_Master(ErrCode)
Call FillData
mLock.UnlockUI
If txtDocNo1.enabled Then txtDocNo1.SetFocus
'txtYear.Locked = False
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


Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   'frmEMSS820.Show 1
   Call ShowPopUpDocNo
   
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


Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim PageTitel As String
   PageTitel = TITLE_NAME
   If gCurrBudgetEquipType = gConst_IN_BUDGET Then
      PageTitel = "บัญชีเครื่องจักรกลที่ควรจำหน่าย"
      Label1.Caption = "เลขที่บัญชีเครื่องจักรกลที่ควรจำหน่าย"
   End If
    frmMain.lblScreenName.Caption = PageTitel
    frmMain.cStatusBar1.FormNo = SCREEN_ID
    Call HideMainMenu(True)
   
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

   If Not mCArray Is Nothing Then Set mCArray = Nothing
   If Not mCGridEx Is Nothing Then Set mCGridEx = Nothing
   If Not mLock Is Nothing Then Set mLock = Nothing
   Set frmEMSS801 = Nothing
   Call ShowMainMenu(True)
    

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
   mScreenMasterMode.Mode = Initial
   
   '!!! Must Call ControlPermission Before InitForm_Stype !!!
   Call ControlPermission
   Call InitForm_Style(Me, True, True)
   
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
      MskMachine.Mask = gConstMachineMask9
   Else ' นอกเงินทุน
      MskMachine.Mask = gConstMachineMask8
   End If
   Call bSetUI(mScreenMasterMode.Mode)
   Call InitGrid
   
   If gCboOfficer Is Nothing Then GoTo BEFORE_EXIT
   
   cboCommitee1.Clone = gCboOfficer
   cboCommitee2.Clone = gCboOfficer
   cboCommitee3.Clone = gCboOfficer
   
   cboCommitee1.LockLevel = cbsOffice
   cboCommitee2.LockLevel = cbsOffice
   cboCommitee3.LockLevel = cbsOffice
   
   Shape1.FillColor = COLOR_TAB_PANEL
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

Private Function ControlPermission() As Boolean
On Error GoTo ErrHandle
   
   Me.tag = mOBJECT_CODE
   cmdAdd.tag = gE8_CMD_ADD
   cmdEdit.tag = gE8_CMD_EDIT
   cmdDelete.tag = gE8_CMD_DELETE
   cmdPrint.tag = gE8_CMD_PRINT
   cmdSearch.tag = gE8_CMD_SERACH
   cmdFind(1).tag = gE8_CMD_SERACH
   'Call SetTagPermission(Me, mOBJECT_CODE, True)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ControlPermission")
   Err.Raise gErrhandler.LastErrNo, "ControlPermission", gErrhandler.LastErrMsg
End Function


Private Sub InitGrid()
On Error GoTo ErrHandle

Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Call Grid_Init_Default(grdEX, False, True, True)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "หมายเลขเครื่องจักรกล", 3, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายละเอียดเครื่องจักรกล", 4, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "การตรวจสอบคุรุภัณฑ์", 3, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาซื้อหรือได้มา", 2, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุ", 3, jgexAlignLeft)
If gCurrBudgetEquipType = gConst_IN_BUDGET Then
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ตรวจสภาพเครื่องจักรกล เพื่อจำหน่าย", 6, jgexAlignLeft)
Else
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่จน. 2", 3, jgexAlignLeft)
End If
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "DOH_ID", 0, jgexAlignCenter, jgexNoButton, , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "JN1_D_ID", 0, jgexAlignCenter, jgexNoButton, , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "FLAG_EQUIP_AUDIT", 0, jgexAlignCenter, jgexNoButton, , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "EQ_DOH_NO", 0, jgexAlignCenter, jgexNoButton, , False)
m_TotalWidth = 18
   
Call CrateGrid(grdEX, m_GXColumns, m_TotalWidth)

Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray
Call mCArray.init(CONST_COL_COUNT)
Call mCGridEx.InitObject(grdEX, mCArray, , False)

mCGridEx.ColumnFormat(CONST_NO + 1) = cfNumeric
mCGridEx.ColumnFormat(CONST_DOH_NO + 1) = cfNone
mCGridEx.ColumnFormat(CONST_EQUIP_NAME + 1) = cfNone
mCGridEx.ColumnFormat(CONST_UNIT_PRICE + 1) = cfNone
mCGridEx.ColumnFormat(CONST_MARK + 1) = cfNone
mCGridEx.ColumnFormat(CONST_DOC_NO2 + 1) = cfNone
mCGridEx.AutoSortColumn = False
mCGridEx.NotColumnResize = True

grdEX.Columns(CONST_EQUIP_NAME + 1).Width = 3570
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub Chk_Enable_Cmd_Detail()
On Error GoTo ErrHandle
If optBetweenYear.value Then
   cmdAddDetail.enabled = True
Else
   cmdAddDetail.enabled = False
End If

If grdEX.ItemCount > 0 Then
   cmdEditDetail.enabled = True
   If optBetweenYear.value Then
      cmdDeleteDetail.enabled = True
   Else
      cmdDeleteDetail.enabled = False
   End If
Else
   cmdEditDetail.enabled = False
   cmdDeleteDetail.enabled = False
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Chk_Enable_Cmd_Detail")
   Err.Raise gErrhandler.LastErrNo, "Chk_Enable_Cmd_Detail", gErrhandler.LastErrMsg
End Sub

Private Function bSetUI(ByVal enScrMode As Enum_ScrMode) As Boolean
On Error GoTo ErrHandle
Dim sBlank As String
Dim UI As control
sBlank = ""
   Select Case enScrMode
      Case Enum_ScrMode.Initial
      
         cmdAdd.enabled = cBoolTag(cmdAdd.tag)        'True
         cmdEdit.enabled = False
         cmdDelete.enabled = False
         cmdSearch.enabled = False
         cmdPrint.enabled = False
         cmdAdd.Visible = True
         cmdEdit.Visible = False
         cmdDelete.Visible = False
         cmdSearch.Visible = True
         cmdPrint.Visible = False
         cmdSave.Visible = False
         cmdCancel.Visible = False
         cmdExit.Visible = True
         
         For Each UI In Controls
            If TypeOf UI Is SmartTextBox Then
               If UI.name <> txtDocNo1.name Then
                  UI.Locked = True
                  UI.TabStop = False
                  UI.Text = ""
                  UI.tag = ""
               End If
               
               If UI.name = txtPosition_1.name Or UI.name = txtPosition_2.name Or UI.name = txtPosition_3.name Then
                  UI.enabled = False
               End If
            ElseIf TypeOf UI Is OptionButton Then
               UI.enabled = False
            ElseIf TypeOf UI Is MaskEdBox Then
               UI.enabled = False
               If UI.name = mskDate.name Then
                  UI.Text = "__/__/____"
               ElseIf UI.name = MskMachine.name Then
                  If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
                     UI.Text = gConstMachineFormat9
                  Else ' นอกเงินทุน
                     UI.Text = gConstMachineFormat8
                  End If
                  UI.tag = ""
               End If
            ElseIf TypeOf UI Is CommandButton Then
               If UI.name = cmdExit.name Then
                  UI.enabled = True
               ElseIf UI.name = cmdAdd.name Or UI.name = cmdSearch.name Then
                  UI.enabled = cBoolTag(UI.tag)  'True
               ElseIf UI.name = "cmdFind" Then
                  If UI.Index = 1 Then
                     UI.enabled = cBoolTag(UI.tag) ' True
                  Else
                     UI.enabled = False
                  End If
               Else
                  UI.enabled = False
               End If
'PENG 26/11/2553 CBOSELECT COMMITTEE
            ElseIf TypeOf UI Is ComboSelect Then
                  UI.enabled = False
                  UI.Locked = True
                  UI.Text = sBlank
            End If
         Next

      Case Enum_ScrMode.Add
      
         cmdAdd.enabled = False
         cmdSave.enabled = True
         cmdCancel.enabled = True
         cmdEdit.Visible = False
         cmdDelete.Visible = False
         cmdSearch.Visible = False
         cmdPrint.Visible = False
         cmdSave.Visible = True
         cmdCancel.Visible = True
         cmdExit.Visible = False
         
         For Each UI In Controls
            If TypeOf UI Is SmartTextBox Then
               If UI.name <> txtUsrCreate.name And UI.name <> txtUsrDate.name And _
                  UI.name <> txtUsrUpdate.name And UI.name <> txtUsrUpdateDate.name And _
                  UI.name <> txtMachineDesc.name And UI.name <> txtPrice.name Then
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
               
               If UI.name = txtPosition_1.name Or UI.name = txtPosition_2.name Or UI.name = txtPosition_3.name Then
                  UI.enabled = True
               End If
            ElseIf TypeOf UI Is OptionButton Then
               UI.enabled = True
            ElseIf TypeOf UI Is MaskEdBox Then
               UI.enabled = True
               If UI.name = mskDate.name Then
                  UI.Text = "__/__/____"
               ElseIf UI.name = MskMachine.name Then
                  If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
                     UI.Text = gConstMachineFormat9
                  Else
                     UI.Text = gConstMachineFormat8
                  End If
                  UI.tag = ""
                  UI.enabled = False
               End If
            ElseIf TypeOf UI Is CommandButton Then
               If UI.name = cmdSave.name Or UI.name = cmdCancel.name Or UI.name = cmdCalen.name Or UI.name = cmdAddDetail.name Then
                  UI.enabled = True
               ElseIf UI.name = "cmdFind" Then
                  If UI.Index = 0 Then
                     UI.enabled = False
                  Else
                     UI.enabled = False
                  End If
               Else
                  UI.enabled = False
               End If
            ElseIf TypeOf UI Is ComboSelect Then
                  UI.Locked = False
                  UI.enabled = True
                  UI.Text = sBlank
            End If
         Next
         
      Case Enum_ScrMode.Edit
      
         cmdEdit.enabled = False
         cmdSave.enabled = True
         cmdCancel.enabled = True
         cmdAdd.Visible = False
         cmdDelete.Visible = False
         cmdSearch.Visible = False
         cmdPrint.Visible = False
         cmdSave.Visible = True
         cmdCancel.Visible = True
         cmdExit.Visible = False
         
         For Each UI In Controls
            If TypeOf UI Is SmartTextBox Then
               If UI.name <> txtUsrCreate.name And UI.name <> txtUsrDate.name And _
                  UI.name <> txtUsrUpdate.name And UI.name <> txtUsrUpdateDate.name And _
                  UI.name <> txtMachineDesc.name And UI.name <> txtPrice.name And UI.name <> txtYear.name Then
                     UI.Locked = False
                     UI.TabStop = True
               Else
                  UI.Locked = True
                  UI.TabStop = False
               End If
               
               If UI.name = txtPosition_1.name Or UI.name = txtPosition_2.name Or UI.name = txtPosition_3.name Then
                  UI.enabled = True
               End If
            ElseIf TypeOf UI Is OptionButton Then
               UI.enabled = False
            ElseIf TypeOf UI Is MaskEdBox Then
               UI.enabled = True
            ElseIf TypeOf UI Is CommandButton Then
               If UI.name = cmdSave.name Or UI.name = cmdCancel.name Or UI.name = cmdCalen.name Or UI.name = cmdAddDetail.name Then
                  UI.enabled = True
               ElseIf UI.name = "cmdFind" Then
                  If UI.Index = 0 Then
                     UI.enabled = True
                  Else
                     UI.enabled = False
                  End If
               Else
                  UI.enabled = False
               End If
            ElseIf TypeOf UI Is ComboSelect Then
                  UI.Locked = False
                  UI.enabled = True
            End If
         Next
         
   End Select
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "bSetUI")
   Err.Raise gErrhandler.LastErrNo, "bSetUI", gErrhandler.LastErrMsg
End Function

Private Sub grdEX_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

If mScreenDetailMode.Mode <> Add Then
   Call FillData
End If

   If mScreenMasterMode.Mode = Add Or mScreenMasterMode.Mode = Edit Then
      If grdEX.Rowcount > 0 Then
         cboCommitee1.Locked = False
         cboCommitee2.Locked = False
         cboCommitee3.Locked = False
      End If
   Else
      cboCommitee1.Locked = True
      cboCommitee2.Locked = True
      cboCommitee3.Locked = True
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdEX_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdEX_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


If mScreenDetailMode.Mode <> Add Then
   Call FillData
End If


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdEX_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskDate_GotFocus()
On Error GoTo ErrHandle


Call SetHighLightMaskEdBox(mskDate)


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskMachine_Change()
On Error GoTo ErrHandle


   txtMachineDesc.Text = ""
   txtPrice.Text = ""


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
         If Not CheckYear Then GoTo BEFORE_EXIT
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

Private Sub optBetweenYear_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
If Not mblnCancelQuestion Then
   If MsgBox("ต้องการเปลี่ยนเป็นจำหน่าย ระหว่างปีหรือไม่", vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      optDailyYear.value = True
      GoTo BEFORE_EXIT
   End If
   Call ClearData_Detail
   mCArray.Clear
   mCGridEx.Rebind
   cmdList.Caption = "แสดงรายการเครื่องจักรกล ที่ควรจำหน่าย ระหว่างปีฯ"
   cmdAddDetail.enabled = True
End If

cmdList.enabled = True

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "optBetweenYear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optDailyYear_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
If Not mblnCancelQuestion Then
   If MsgBox("ต้องการเปลี่ยนเป็นจำหน่าย ประจำปีหรือไม่", vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      optBetweenYear.value = True
      GoTo BEFORE_EXIT
   End If
   mCArray.Clear
   mCGridEx.Rebind
   cmdList.Caption = "แสดงรายการเครื่องจักรกล ที่ควรจำหน่าย ประจำปีฯ"
   cmdEditDetail.Caption = "แก้ไขรายการ"
   cmdDeleteDetail.Caption = "ลบรายการ"
   Call ClearData_Detail
   Call FillData
   mScreenDetailMode.Mode = Initial
   cmdSave.enabled = True
End If

cmdList.enabled = True
cmdAddDetail.enabled = False
cmdEditDetail.enabled = False
cmdDeleteDetail.enabled = False
Call Lock_ForEdit(False)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "optDailyYear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function GetMachine_No() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pData(2) As String
Dim sDoh_No As String
Dim sYear As String
Dim sMsgThai As String
Dim sFlag As String
Dim sIsOrgCenter As String

GetMachine_No = False

sDoh_No = Trim$(Replace(MskMachine.Text, "-", ""))
If optBetweenYear.value = True Then
   sYear = val(Trim$(txtYear.Text)) + 1
Else
   sYear = Trim$(txtYear.Text)
End If
If optDailyYear.value = True Then sFlag = "Y" Else sFlag = "N"
If gUser.IsOrgCenter Then sIsOrgCenter = "Y" Else sIsOrgCenter = "N"

pSASD = gSaSc.SASDAlloc
If Not modUtil.SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", "JN1") Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "DOH_NO", sDoh_No) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sYear) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "FLAG_YEARLY", sFlag) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "IS_ORG_CENTER", sIsOrgCenter) Then GoTo BEFORE_EXIT
mServiceName = "E8_GetEquip"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT

If rcode <= 0 Then
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
   txtMachineDesc.Text = ""
   txtPrice.Text = ""
   Call GetResMsg(0, GetMsg(No_Data_Found, vbNewLine & " หมายเลขเครื่องจักรกล"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   'Call GetResMsg(0, GetMsg(No_Data_Found, vbNewLine & " หมายเลขเครื่องจักรกลในหน่วยงาน"), , vbExclamation, MSG_TITLE_EXCLAMATION) splerk modify 07/07/2547
   GoTo BEFORE_EXIT
ElseIf val(sData) = RET_INVALID_PRECONDITION Or val(sData) = RET_DUPLICATE_DATA Then
   sMsgThai = gSaSc.SASDGetValue(rcode, RET_MSG_TH)
   Call GetResMsg(0, GetMsg(Invalid_Data, , sMsgThai), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) = 21000 Then
   sMsgThai = gSaSc.SASDGetValue(rcode, RET_MSG_TH)
   If Not MsgCheck_DohNo(MskMachine.Text, sMsgThai) Then
      GoTo BEFORE_EXIT
   End If
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

pData(0) = SASDGetValue(gSaSc, rcode, "DOH_ID")
pData(1) = SASDGetValue(gSaSc, rcode, "DOH_NAME")
pData(2) = SASDGetValue(gSaSc, rcode, "COST")

MskMachine.tag = Trim$(pData(0))
txtMachineDesc.Text = pData(1)
txtPrice.Text = Format_Number(pData(2), 2, True)

GetMachine_No = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetMachine_No")
   Err.Raise gErrhandler.LastErrNo, "GetMachine_No", gErrhandler.LastErrMsg
End Function

Private Function GetMachine_Audit(ByVal sDoh_No As String, ByRef blnDupAct3 As Boolean, ByRef blnDupAct6 As Boolean, ByRef sRetrunBudgetYear As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pData(2) As String
Dim sYear As String
Dim sFlag As String
Dim sMsgThai As String
GetMachine_Audit = False
blnDupAct3 = False
blnDupAct6 = False

sYear = Trim$(txtYear.Text)
If optDailyYear.value = True Then sFlag = "Y" Else sFlag = "N"

pSASD = gSaSc.SASDAlloc
If Not modUtil.SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", "JN1") Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "DOH_NO", sDoh_No) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sYear) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "FLAG_YEARLY", sFlag) Then GoTo BEFORE_EXIT
mServiceName = "E8_GetEquip"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
If rcode <= 0 Then
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
   GoTo BEFORE_EXIT
ElseIf val(sData) = RET_DUPLICATE_DATA Then
   blnDupAct3 = True
   If gCurrBudgetEquipType = gConst_IN_BUDGET Then
      sMsgThai = "รายการเครื่องจักรกลที่ควรจำหน่าย " & vbNewLine & "จากการตรวจสอบพัสดุประจำปี อยู่ในรายการของบัญชีเครื่องจักรกลที่ควรจำหน่าย " & vbNewLine & "ในปีงบประมาณนี้แล้ว"
   Else
      sMsgThai = "รายการเครื่องจักรกลที่ควรจำหน่าย " & vbNewLine & "จากการตรวจสอบพัสดุประจำปี อยู่ในรายการของจน.1 " & vbNewLine & "ในปีงบประมาณนี้แล้ว"
   End If
   Call GetResMsg(0, GetMsg(Invalid_Data, , sMsgThai), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) = RET_INVALID_PRECONDITION Then
   GetMachine_Audit = False
   GoTo BEFORE_EXIT
ElseIf val(sData) = 21000 Then
   sRetrunBudgetYear = gSaSc.SASDGetValue(rcode, RET_MSG_TH)
   blnDupAct6 = True
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

GetMachine_Audit = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetMachine_Audit")
   Err.Raise gErrhandler.LastErrNo, "GetMachine_Audit", gErrhandler.LastErrMsg
End Function

Private Function LoadData_Audit(ByRef ErrCode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String, sMsgThai As String, sAudit As String
Dim pData() As String
Dim sYear As String
Dim COMM1_NAME As String
Dim COMM1_POS As String
Dim COMM2_NAME As String
Dim COMM2_POS As String
Dim COMM3_NAME As String
Dim COMM3_POS As String
Dim i As Long
LoadData_Audit = False
Dim blnCheckAct3 As Boolean
Dim blnCheckAct6 As Boolean
Dim lngResult As Long
Dim blnEOF As Boolean
Dim out_DOH_NO As String
Dim out_EQUIP_NAME As String
Dim out_COST As String
Dim out_DOH_ID As String

Dim lng_TempCnt As Long
Dim lng_DOH_NO As Long
Dim lng_EQUIP_NAME As Long
Dim lng_COST As Long
Dim lng_DOH_ID As Long

lng_DOH_NO = 1
lng_EQUIP_NAME = 1
lng_COST = 1
lng_DOH_ID = 1

'mCArray.Clear
'mCGridEx.DataClear

If optBetweenYear.value Then
   sAudit = "B"
ElseIf optDailyYear.value Then
   sAudit = "Y"
Else
   'Another Case
End If

sYear = val(val(Trim$(txtYear.Text)) - 1)

pSASD = gSaSc.SASDAlloc
If Not modUtil.SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "AUDIT_TYPE", sAudit) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sYear) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
mServiceName = "E8_LstEquipAudit"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT

If rcode <= 0 Then
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If
sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
   LoadData_Audit = True
   ErrCode = ERR_CODE_NO_DATA
   Call GetResMsg(0, GetMsg(No_Data_Found), , vbInformation, MSG_TITLE_INFORMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) = RET_INVALID_PRECONDITION Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG_TH")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, sData, , vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, "ROW_COUNT")
COMM1_NAME = gSaSc.SASDGetValue(rcode, "COMM1_NAME")
COMM1_POS = gSaSc.SASDGetValue(rcode, "COMM1_POS")
COMM2_NAME = gSaSc.SASDGetValue(rcode, "COMM2_NAME")
COMM2_POS = gSaSc.SASDGetValue(rcode, "COMM2_POS")
COMM3_NAME = gSaSc.SASDGetValue(rcode, "COMM3_NAME")
COMM3_POS = gSaSc.SASDGetValue(rcode, "COMM3_POS")
cboCommitee1.Text = COMM1_NAME
txtPosition_1.Text = COMM1_POS
cboCommitee2.Text = COMM2_NAME
txtPosition_2.Text = COMM2_POS
cboCommitee3.Text = COMM3_NAME
txtPosition_3.Text = COMM3_POS
Rowcount = val(sData)

out_DOH_NO = gSaSc.SASDGetValue(rcode, "DOH_NO")
out_EQUIP_NAME = gSaSc.SASDGetValue(rcode, "EQUIP_NAME")
out_COST = gSaSc.SASDGetValue(rcode, "COST")
out_DOH_ID = gSaSc.SASDGetValue(rcode, "DOH_ID")
lng_TempCnt = 0
ReDim pData(CONST_COL_COUNT - 1) As String
For i = 0 To Rowcount - 1
   pData(CONST_DOH_NO) = Trim$(GetParam(out_DOH_NO, lng_DOH_NO, blnEOF))
   
   lngResult = mCArray.FindItem(CONST_DOH_NO, Trim$(Format_Machine(pData(CONST_DOH_NO))))
   If lngResult > 0 Then GoTo STEP_OUT
   
   If Not GetMachine_Audit(Trim$(pData(CONST_DOH_NO)), blnCheckAct3, blnCheckAct6, sMsgThai) Then
      If blnCheckAct3 Then
         Exit For
'      Else    SpLerk Modify 07/07/2547
'         GoTo STEP_OUT
      End If
      If blnCheckAct6 Then
         If Not MsgCheck_DohNo(Trim$(Format_Machine(pData(CONST_DOH_NO))), sMsgThai) Then
            GoTo STEP_OUT
         End If
      End If
   End If
   lng_TempCnt = mCArray.ItemCount + 1
   pData(CONST_NO) = lng_TempCnt
   pData(CONST_EQUIP_NAME) = Trim$(GetParam(out_EQUIP_NAME, lng_EQUIP_NAME, blnEOF))
   pData(CONST_UNIT_PRICE) = Format_Number(Trim$(GetParam(out_COST, lng_COST, blnEOF)), 2, True)
   pData(CONST_MARK) = ""
   pData(CONST_DOC_NO2) = ""
   pData(CONST_DOH_ID) = Trim$(GetParam(out_DOH_ID, lng_DOH_ID, blnEOF))
   pData(CONST_JN1_D_ID) = ""
   
   If optDailyYear.value Then
      pData(CONST_FLAG_EQUIP_AUDIT) = "Y"
   Else
      pData(CONST_FLAG_EQUIP_AUDIT) = "N"
   End If
   
   pData(CONST_DOH_NO) = Format_Machine(pData(CONST_DOH_NO))
   
   If Trim$(pData(CONST_FLAG_EQUIP_AUDIT)) = "Y" Then
      pData(CONST_EQUIP_AUDIT_NAME) = "ประจำปี"
   Else
      pData(CONST_EQUIP_AUDIT_NAME) = "ระหว่างปี"
   End If
   
   mCArray.Add pData
  
STEP_OUT:
  '-----ไม่ add data ลง grid
Next

mCGridEx.Rebind
LoadData_Audit = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData_Audit")
   Err.Raise gErrhandler.LastErrNo, "LoadData_Audit", gErrhandler.LastErrMsg
End Function

Private Function MsgCheck_DohNo(ByVal sDohNo As String, ByVal sBudgetYear As String) As Boolean
On Error GoTo ErrHandle
Dim sMsg As String
sMsg = "หมายเลขเครื่องจักรกล " & sDohNo & vbNewLine & "เคยมีประวัติซ่อมปรับปรุงสภาพครั้งสุดท้ายปี " & sBudgetYear & vbNewLine & "ต้องการทำ จน.1 หรือไม่"

MsgCheck_DohNo = False
frmMsgBox.NotWordWrap = True
If MsgBox(sMsg, vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
MsgCheck_DohNo = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MsgCheck_DohNo")
   Err.Raise gErrhandler.LastErrNo, "MsgCheck_DohNo", gErrhandler.LastErrMsg
End Function

Private Function Insert_ToDB() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String, sDataThai As String
Dim sDOC_NO As String, sDoc_Date As String
Dim sYear As String, sFlag As String
Dim sCommotitee_Name1 As String, sCommotitee_Name2 As String
Dim sCommotitee_Name3 As String
Dim sPOSITION_1 As String, sPOSITION_2 As String
Dim sPOSITION_3 As String
Dim sDoh_ID As String, sFlag_Equip As String
Dim sUnit_Price As String, sReMark As String
Dim i As Long, lngRowCount As Long
Dim mServiceName As String
Dim sMsgThai As String
Insert_ToDB = False
sDOC_NO = Trim$(txtDocNo1.Text)
sDoc_Date = DateDMY2YMD(Trim$(mskDate.Text))
sCommotitee_Name1 = Trim$(cboCommitee1.Text)
sCommotitee_Name2 = Trim$(cboCommitee2.Text)
sCommotitee_Name3 = Trim$(cboCommitee3.Text)
sYear = Trim$(txtYear.Text)
If optDailyYear.value = True Then sFlag = "Y" Else sFlag = "N"
sPOSITION_1 = Trim$(txtPosition_1.Text)
sPOSITION_2 = Trim$(txtPosition_2.Text)
sPOSITION_3 = Trim$(txtPosition_3.Text)

pSASD = gSaSc.SASDAlloc
If Not modUtil.SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "DOC_NO", sDOC_NO) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "DOC_DATE", sDoc_Date) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sYear) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "FLAG_YEARLY", sFlag) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "COMMITTEE_NAME1", sCommotitee_Name1) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "COMMITTEE_NAME2", sCommotitee_Name2) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "COMMITTEE_NAME3", sCommotitee_Name3) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "POSITION1", sPOSITION_1) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "POSITION2", sPOSITION_2) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "POSITION3", sPOSITION_3) Then GoTo BEFORE_EXIT
'ROW_COUNT
lngRowCount = 0
For i = 1 To mCArray.ItemCount
  If Trim$(mCArray.data(i, CONST_DOC_NO2)) = "" Then
      sDoh_ID = Trim$(mCArray.data(i, CONST_DOH_ID))
      sFlag_Equip = Trim$(mCArray.data(i, CONST_FLAG_EQUIP_AUDIT))
      sUnit_Price = Format_Number(Trim$(mCArray.data(i, CONST_UNIT_PRICE)), 2, False)
      sReMark = Trim$(mCArray.data(i, CONST_MARK))
      If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "DOH_ID", sDoh_ID, lngRowCount) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "FLAG_EQUIP_AUDIT", sFlag_Equip, lngRowCount) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "UNIT_PRICE", sUnit_Price, lngRowCount) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "REMARK", sReMark, lngRowCount) Then GoTo BEFORE_EXIT
      lngRowCount = lngRowCount + 1
  End If
Next

If Not modUtil.SASDAddVar(gSaSc, pSASD, "ROW_COUNT", CStr(lngRowCount)) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
mServiceName = "E8_InsJN1"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT

If rcode <= 0 Then
   Call GetResMsg(0, GetMsg(Add_Data_Fail), mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DUPLICATE_DATA Then
   sDataThai = gSaSc.SASDGetValue(rcode, RET_MSG_TH)
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   If Trim$(sDataThai) <> "" Then
      Call GetResMsg(0, GetMsg(Add_Data_Fail, vbNewLine & sDataThai), sData, vbCritical, MSG_TITLE_CRITICAL)
   Else
      If gCurrBudgetEquipType = gConst_IN_BUDGET Then
         Call GetResMsg(0, GetMsg(Add_Data_Fail, vbNewLine & "เลขที่บัญชีเครื่องจักรกลที่ควรจำหน่าย ซ้ำ"), sData, vbCritical, MSG_TITLE_CRITICAL)
      Else
         Call GetResMsg(0, GetMsg(Add_Data_Fail, vbNewLine & "เลขที่บันทึกข้อความ จน.1 ซ้ำ"), sData, vbCritical, MSG_TITLE_CRITICAL)
      End If
   End If
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   sMsgThai = gSaSc.SASDGetValue(rcode, "RET_MSG_TH")
   If Len(sMsgThai) > 0 Then
      gDetail = sData
      MsgBox sMsgThai, vbExclamation
      GoTo BEFORE_EXIT
   End If
   Call GetResMsg(0, GetMsg(Add_Data_Fail), sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If
Insert_ToDB = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Insert_ToDB")
   Err.Raise gErrhandler.LastErrNo, "Insert_ToDB", gErrhandler.LastErrMsg
End Function

Private Function Delete_ToDB() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim sJN1_ID As String

Dim mServiceName As String
Delete_ToDB = False

sJN1_ID = Trim$(txtDocNo1.tag)

pSASD = gSaSc.SASDAlloc
If Not modUtil.SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "JN1_ID", sJN1_ID) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
mServiceName = "E8_DelJN1"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT

If rcode <= 0 Then
   Call GetResMsg(0, GetMsg(Delete_Data_Fail), mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_INVALID_PRECONDITION Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG_TH")
   Call GetResMsg(0, GetMsg(Delete_Data_Fail, vbNewLine & sData), sData, vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
'   If gCurrBudgetEquipType = gConst_IN_BUDGET Then
'      Call GetResMsg(0, GetMsg(Delete_Data_Fail, vbNewLine & "มีข้อมูลตรวจสภาพเครื่องจักรกลเพื่อจำหน่าย"), sData, vbCritical, MSG_TITLE_CRITICAL)
'   Else
'      Call GetResMsg(0, GetMsg(Delete_Data_Fail, vbNewLine & "มีข้อมูลใน จน.2"), sData, vbCritical, MSG_TITLE_CRITICAL)
'   End If
ElseIf val(sData) = RET_INVALID_DATABASE Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(0, GetMsg(Delete_Data_Fail, vbNewLine & "มีข้อมูลคณะกรรมการแล้ว"), sData, vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(0, GetMsg(Delete_Data_Fail), sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

Delete_ToDB = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Delete_ToDB")
   Err.Raise gErrhandler.LastErrNo, "Delete_ToDB", gErrhandler.LastErrMsg
End Function

Private Function Update_ToDB() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String, sDataThai As String
Dim sDOC_NO As String, sDoc_Date As String
Dim sJN1_ID As String, sYear As String
Dim sCommotitee_Name1 As String, sCommotitee_Name2 As String
Dim sCommotitee_Name3 As String
Dim sPOSITION_1 As String, sPOSITION_2 As String
Dim sPOSITION_3 As String
Dim sDoh_ID As String, sFlag_Equip As String
Dim sUnit_Price As String, sReMark As String
Dim i As Long, lngRowCount As Long
Dim mServiceName As String
Dim sMsgThai As String
Update_ToDB = False

sYear = Trim$(txtYear.Text)
sDOC_NO = Trim$(txtDocNo1.Text)
sJN1_ID = Trim$(txtDocNo1.tag)
sDoc_Date = DateDMY2YMD(Trim$(mskDate.Text))
sCommotitee_Name1 = Trim$(cboCommitee1.Text)
sCommotitee_Name2 = Trim$(cboCommitee2.Text)
sCommotitee_Name3 = Trim$(cboCommitee3.Text)
sPOSITION_1 = Trim$(txtPosition_1.Text)
sPOSITION_2 = Trim$(txtPosition_2.Text)
sPOSITION_3 = Trim$(txtPosition_3.Text)
pSASD = gSaSc.SASDAlloc
If Not modUtil.SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "JN1_ID", sJN1_ID) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sYear) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "DOC_NO", sDOC_NO) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "DOC_DATE", sDoc_Date) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "COMMITTEE_NAME1", sCommotitee_Name1) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "COMMITTEE_NAME2", sCommotitee_Name2) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "COMMITTEE_NAME3", sCommotitee_Name3) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "POSITION1", sPOSITION_1) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "POSITION2", sPOSITION_2) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "POSITION3", sPOSITION_3) Then GoTo BEFORE_EXIT

'ROW_COUNT
lngRowCount = 0
For i = 1 To mCArray.ItemCount
  If Trim$(mCArray.data(i, CONST_DOC_NO2)) = "" Then
      sDoh_ID = Trim$(mCArray.data(i, CONST_DOH_ID))
      sFlag_Equip = Trim$(mCArray.data(i, CONST_FLAG_EQUIP_AUDIT))
      sUnit_Price = Format_Number(Trim$(mCArray.data(i, CONST_UNIT_PRICE)), 2, False)
      sReMark = Trim$(mCArray.data(i, CONST_MARK))
      If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "DOH_ID", sDoh_ID, lngRowCount) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "FLAG_EQUIP_AUDIT", sFlag_Equip, lngRowCount) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "UNIT_PRICE", sUnit_Price, lngRowCount) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "REMARK", sReMark, lngRowCount) Then GoTo BEFORE_EXIT
      lngRowCount = lngRowCount + 1
  End If
Next
If Not modUtil.SASDAddVar(gSaSc, pSASD, "DOH_ID_ALL", sDOH_ID_ALL) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "ROW_COUNT", CStr(lngRowCount)) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
mServiceName = "E8_UpdJN1"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
If rcode <= 0 Then
   Call GetResMsg(0, GetMsg(edit_Data_Fail), mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DUPLICATE_DATA Then
   sDataThai = gSaSc.SASDGetValue(rcode, RET_MSG_TH)
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   If Trim$(sDataThai) <> "" Then
      Call GetResMsg(0, GetMsg(edit_Data_Fail, vbNewLine & sDataThai), sData, vbCritical, MSG_TITLE_CRITICAL)
   Else
      If gCurrBudgetEquipType = gConst_IN_BUDGET Then
         Call GetResMsg(0, GetMsg(edit_Data_Fail, vbNewLine & "เลขที่บัญชีเครื่องจักรกลที่ควรจำหน่าย ซ้ำ"), sData, vbCritical, MSG_TITLE_CRITICAL)
      Else
         Call GetResMsg(0, GetMsg(edit_Data_Fail, vbNewLine & "เลขที่บันทึกข้อความ จน.1 ซ้ำ"), sData, vbCritical, MSG_TITLE_CRITICAL)
      End If
   End If
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   sMsgThai = gSaSc.SASDGetValue(rcode, "RET_MSG_TH")
   If Len(sMsgThai) > 0 Then
      gDetail = sData
      MsgBox sMsgThai, vbExclamation
      GoTo BEFORE_EXIT
   End If
   Call GetResMsg(0, GetMsg(edit_Data_Fail), sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

Update_ToDB = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Update_ToDB")
   Err.Raise gErrhandler.LastErrNo, "Update_ToDB", gErrhandler.LastErrMsg
End Function

Private Function LoadData(ByRef ErrCode As Long, ByVal sServiceType As String, sCode As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim pData() As String
Dim sFlag As String, sMskDate As String
Dim sUsrCreate As String, sUsrCreateDate As String
Dim sUsrUpdate As String, sUsrUpdateDate As String
Dim i As Long
Dim sTemp As String
LoadData = False
mCArray.Clear
mCGridEx.DataClear

pSASD = gSaSc.SASDAlloc
If Not modUtil.SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", sServiceType) Then GoTo BEFORE_EXIT

If sServiceType = "S" Then
   If Not SASDAddVar(gSaSc, pSASD, "JN1_ID", sCode) Then GoTo BEFORE_EXIT
Else
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "DOC_NO", sCode) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
End If
mServiceName = "E8_GetJN1"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT

If rcode <= 0 Then
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
   mCGridEx.Rebind
   LoadData = True
   ErrCode = ERR_CODE_NO_DATA
   If gCurrBudgetEquipType = gConst_IN_BUDGET Then
      Call GetResMsg(0, GetMsg(No_Data_Found, "เลขที่บัญชีเครื่องจักรกลที่ควรจำหน่าย"), , vbInformation, MSG_TITLE_INFORMATION)
   Else
      Call GetResMsg(0, GetMsg(No_Data_Found, "เลขที่บันทึกข้อความ จน.1"), , vbInformation, MSG_TITLE_INFORMATION)
   End If
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

txtDocNo1.tag = SASDGetValue(gSaSc, rcode, "JN1_ID")
txtYear.Text = SASDGetValue(gSaSc, rcode, "BUDGET_YEAR")
cboCommitee1.Text = SASDGetValue(gSaSc, rcode, "COMMITTEE_NAME1")
cboCommitee2.Text = SASDGetValue(gSaSc, rcode, "COMMITTEE_NAME2")
cboCommitee3.Text = SASDGetValue(gSaSc, rcode, "COMMITTEE_NAME3")
txtPosition_1.Text = SASDGetValue(gSaSc, rcode, "POSITION1")
txtPosition_2.Text = SASDGetValue(gSaSc, rcode, "POSITION2")
txtPosition_3.Text = SASDGetValue(gSaSc, rcode, "POSITION3")
sUsrCreate = SASDGetValue(gSaSc, rcode, "CREATE_USER")
sUsrCreateDate = SASDGetValue(gSaSc, rcode, "CREATE_DATETIME")
sUsrUpdate = SASDGetValue(gSaSc, rcode, "UPDATE_USER")
sUsrUpdateDate = SASDGetValue(gSaSc, rcode, "UPDATE_DATETIME")
txtUsrCreate.Text = sUsrCreate
txtUsrDate.Text = ThaiDate(sUsrCreateDate)
txtUsrUpdate.Text = sUsrUpdate
txtUsrUpdateDate.Text = ThaiDate(sUsrUpdateDate)

sMskDate = SASDGetValue(gSaSc, rcode, "DOC_DATE")
If sMskDate <> "" Then
   mskDate.Text = ThaiDate(sMskDate, True)
End If

sFlag = SASDGetValue(gSaSc, rcode, "FLAG_YEARLY")
If sFlag = "Y" Then
   mLock.UnlockUI
   mblnCancelQuestion = True
   optDailyYear.value = True
   mblnCancelQuestion = False
   mLock.LockUI
Else
   mLock.UnlockUI
   mblnCancelQuestion = True
   optBetweenYear.value = True
   mblnCancelQuestion = False
   mLock.LockUI
End If

sData = gSaSc.SASDGetValue(rcode, "ROW_COUNT")
Rowcount = val(sData)
ReDim pData(CONST_COL_COUNT - 1) As String
sDOH_ID_ALL = ""
For i = 0 To Rowcount - 1
   pData(CONST_NO) = i + 1
   pData(CONST_DOH_NO) = SASDGetValue_Array(gSaSc, rcode, "DOH_NO", i)
   pData(CONST_EQUIP_NAME) = SASDGetValue_Array(gSaSc, rcode, "EQUIP_NAME", i)
   pData(CONST_UNIT_PRICE) = Format_Number(SASDGetValue_Array(gSaSc, rcode, "UNIT_PRICE", i), 2, True)
   pData(CONST_MARK) = SASDGetValue_Array(gSaSc, rcode, "REMARK", i)
   pData(CONST_DOC_NO2) = SASDGetValue_Array(gSaSc, rcode, "DOC_NO", i)
   pData(CONST_DOH_ID) = SASDGetValue_Array(gSaSc, rcode, "DOH_ID", i)
   pData(CONST_JN1_D_ID) = SASDGetValue_Array(gSaSc, rcode, "JN1_D_ID", i)
   pData(CONST_FLAG_EQUIP_AUDIT) = SASDGetValue_Array(gSaSc, rcode, "FLAG_EQUIP_AUDIT", i)
   pData(CONST_EQ_DOH_NO) = SASDGetValue_Array(gSaSc, rcode, "EQ_DOH_NO", i)
   pData(CONST_EQ_DOH_NO) = Format_DohId(pData(CONST_EQ_DOH_NO))
   pData(CONST_DOH_NO) = Format_Machine(pData(CONST_DOH_NO))
   
   If Trim$(pData(CONST_FLAG_EQUIP_AUDIT)) = "Y" Then
      pData(CONST_EQUIP_AUDIT_NAME) = "ประจำปี"
   Else
      pData(CONST_EQUIP_AUDIT_NAME) = "ระหว่างปี"
   End If
   mCArray.Add pData
Next

mCGridEx.Rebind
LoadData = True
sDOH_ID_ALL = ""
For i = 1 To mCArray.ItemCount
  If Trim$(mCArray.data(i, CONST_DOC_NO2)) = "" Then
   sData = Trim$(mCArray.data(i, CONST_DOH_ID))
      If i <= mCArray.ItemCount Then
         If i = 1 Then
            sDOH_ID_ALL = sData
         Else
            sDOH_ID_ALL = sData & "," & sDOH_ID_ALL
         End If
      End If
   End If
Next i

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub cboCommittee1_GotFocus()
On Error GoTo ErrHandle
Call SetHighLightTextBox(cboCommitee1)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboCommittee1_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboCommittee2_GotFocus()
On Error GoTo ErrHandle
Call SetHighLightTextBox(cboCommitee2)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboCommittee2_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboCommittee3_GotFocus()
On Error GoTo ErrHandle
Call SetHighLightTextBox(cboCommitee3)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboCommittee3_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo1_Change()
On Error GoTo ErrHandle
If mScreenMasterMode.Mode = Initial Then
   mScreenMasterMode.Mode = Initial
   Call bSetUI(Initial)
   If mCArray.ItemCount > 0 Then
      Call mCArray.Clear
      Call mCGridEx.Rebind
   End If
End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo1_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo1_GotFocus()
On Error GoTo ErrHandle
Call SetHighLightTextBox(txtDocNo1)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo1_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo1_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim sCode As String
Dim ErrCode As Long

If KeyCode = vbKeyReturn Then
   If mScreenMasterMode.Mode = Initial Then
      If Trim$(txtDocNo1.Text) = "" Then
         'SendKeys "{TAB}"
      Else
         If Not (cmdSearch.enabled Or cBoolTag(cmdSearch.tag)) Then
            Call ShowMsgbox_NoPermission(TITLE_NAME)
            GoTo BEFORE_EXIT
         End If
         Call bSetUI(mScreenMasterMode.Mode)
         sCode = Trim$(txtDocNo1.Text)
         If Not LoadData(ErrCode, "E", sCode) Then GoTo BEFORE_EXIT
            Call Chk_Enable_Master(ErrCode)
            Call FillData
            mLock.UnlockUI
            If grdEX.ItemCount > 0 Then
               If grdEX.enabled Then grdEX.SetFocus
            End If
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
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo1_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Chk_Enable_Master(ByVal ErrCode As Long)
On Error GoTo ErrHandle

If ErrCode = ERR_CODE_NO_DATA Then
   cmdAdd.enabled = cBoolTag(cmdAdd.tag) ' True
   cmdEdit.enabled = False
   cmdDelete.enabled = False
   cmdPrint.enabled = False
   cmdSearch.enabled = cBoolTag(cmdSearch.tag)     'True
   cmdEdit.Visible = False
   cmdDelete.Visible = False
   cmdPrint.Visible = False
   cmdSearch.Visible = True
   cmdAdd.Visible = True
Else
   cmdAdd.enabled = cBoolTag(cmdAdd.tag)    'True
   cmdEdit.enabled = cBoolTag(cmdEdit.tag)     'True
   cmdDelete.enabled = cBoolTag(cmdDelete.tag)     ' True
   cmdPrint.enabled = cBoolTag(cmdPrint.tag)     ' True
   cmdSearch.enabled = cBoolTag(cmdSearch.tag)     'True
   cmdEdit.Visible = True
   cmdDelete.Visible = True
   cmdPrint.Visible = True
   cmdSearch.Visible = True
   cmdAdd.Visible = True
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Chk_Enable_Master")
   Err.Raise gErrhandler.LastErrNo, "Chk_Enable_Master", gErrhandler.LastErrMsg
End Sub


Private Sub TxtMark_GotFocus()
On Error GoTo ErrHandle


Call SetHighLightTextBox(txtMark)


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "TxtMark_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPosition_1_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtPosition_1)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPosition_1_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPosition_2_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtPosition_2)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPosition_2_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPosition_3_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtPosition_3)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPosition_3_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_Change()
On Error GoTo ErrHandle

If mScreenMasterMode.Mode = Add Then
      mCArray.Clear
      mCGridEx.Rebind
      If Not optDailyYear.enabled And Not optBetweenYear.enabled Then
         If optDailyYear.value Then
            cmdList.enabled = True
         End If
         optDailyYear.enabled = True
         optBetweenYear.enabled = True
      End If
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_GotFocus()
On Error GoTo ErrHandle


Call SetHighLightTextBox(txtYear)


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
