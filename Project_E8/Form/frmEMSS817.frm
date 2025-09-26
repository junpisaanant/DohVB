VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS817 
   Appearance      =   0  'Flat
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7590
   ClientLeft      =   -105
   ClientTop       =   1395
   ClientWidth     =   15240
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7590
   ScaleWidth      =   15240
   ShowInTaskbar   =   0   'False
   Begin VB.Frame fraButtom 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "Frame4"
      Height          =   510
      Left            =   90
      TabIndex        =   38
      Top             =   6660
      Width           =   11535
      Begin VB.CommandButton cmdExit 
         Caption         =   "ออก"
         Height          =   375
         Left            =   10140
         TabIndex        =   24
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdAdd 
         Caption         =   "เพิ่ม"
         Height          =   375
         Left            =   60
         TabIndex        =   17
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdEdit 
         Caption         =   "แก้ไข"
         Height          =   375
         Left            =   1500
         TabIndex        =   18
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "ลบ"
         Height          =   375
         Left            =   2940
         TabIndex        =   19
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdSave 
         Caption         =   "บันทึก"
         Height          =   375
         Left            =   8700
         TabIndex        =   22
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ยกเลิก"
         Height          =   375
         Left            =   10140
         TabIndex        =   23
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   375
         Left            =   4440
         TabIndex        =   20
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdPrint 
         Caption         =   "พิมพ์"
         Height          =   375
         Left            =   5910
         TabIndex        =   21
         Top             =   45
         Width           =   1335
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6720
      Left            =   90
      TabIndex        =   25
      Top             =   -45
      Width           =   11550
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
         Height          =   840
         Left            =   45
         TabIndex        =   47
         Top             =   150
         Width           =   11445
         Begin VB.OptionButton optDis 
            BackColor       =   &H00FFFFFF&
            Caption         =   "จำหน่าย ระหว่างปี"
            Height          =   240
            Index           =   1
            Left            =   5715
            TabIndex        =   3
            Top             =   630
            Width           =   2175
         End
         Begin VB.OptionButton optDis 
            BackColor       =   &H00FFFFFF&
            Caption         =   "จำหน่าย ประจำปี"
            Height          =   240
            Index           =   0
            Left            =   3690
            TabIndex        =   2
            Top             =   630
            Width           =   2175
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   345
            Index           =   1
            Left            =   11010
            TabIndex        =   48
            TabStop         =   0   'False
            Top             =   75
            Width           =   375
         End
         Begin EMS.SmartTextBox txtDocNo 
            Height          =   315
            Left            =   8805
            TabIndex        =   0
            Top             =   90
            Width           =   2175
            _ExtentX        =   3836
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
            Left            =   5070
            TabIndex        =   1
            Top             =   210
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
            Caption         =   "เลขที่บันทึกข้อความ จน.5 "
            ForeColor       =   &H000000FF&
            Height          =   330
            Left            =   6870
            TabIndex        =   50
            Top             =   135
            Width           =   1860
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ประจำปีงบประมาณ "
            ForeColor       =   &H00C00000&
            Height          =   330
            Left            =   3195
            TabIndex        =   49
            Top             =   255
            Width           =   1860
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "รายการ"
         Height          =   4125
         Left            =   135
         TabIndex        =   37
         Top             =   1080
         Width           =   11265
         Begin VB.CommandButton cmdListYearEnd 
            Caption         =   "ดึงข้อมูลตรวจสอบพัสดุคงคลังประจำปี"
            Height          =   360
            Left            =   150
            TabIndex        =   61
            Top             =   2190
            Width           =   3645
         End
         Begin VB.CommandButton cmdMakeCode 
            Caption         =   "..."
            Height          =   315
            Left            =   3420
            TabIndex        =   56
            TabStop         =   0   'False
            Top             =   2610
            Width           =   375
         End
         Begin VB.CommandButton cmdMaterial 
            Caption         =   "..."
            Height          =   315
            Left            =   3420
            TabIndex        =   54
            TabStop         =   0   'False
            Top             =   2985
            Width           =   375
         End
         Begin VB.CommandButton cmdAddDetail 
            Caption         =   "เพิ่มรายการ"
            Height          =   315
            Left            =   9915
            TabIndex        =   10
            Top             =   2610
            Width           =   1215
         End
         Begin VB.CommandButton cmdDeleteDetail 
            Caption         =   "ลบรายการ"
            Height          =   315
            Left            =   9915
            TabIndex        =   12
            Top             =   3330
            Width           =   1215
         End
         Begin VB.CommandButton cmdEditDetail 
            Caption         =   "แก้ไขรายการ"
            Height          =   315
            Left            =   9915
            TabIndex        =   11
            Top             =   2970
            Width           =   1215
         End
         Begin GridEX20.GridEX grdEX 
            Height          =   2115
            Left            =   135
            TabIndex        =   4
            Top             =   60
            Width           =   10995
            _ExtentX        =   19394
            _ExtentY        =   3731
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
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
            FormatStyle(1)  =   "frmEMSS817.frx":0000
            FormatStyle(2)  =   "frmEMSS817.frx":015C
            FormatStyle(3)  =   "frmEMSS817.frx":020C
            FormatStyle(4)  =   "frmEMSS817.frx":02C0
            FormatStyle(5)  =   "frmEMSS817.frx":0398
            FormatStyle(6)  =   "frmEMSS817.frx":0450
            ImageCount      =   0
            PrinterProperties=   "frmEMSS817.frx":0530
         End
         Begin EMS.SmartTextBox txtPart_Name 
            Height          =   315
            Left            =   3855
            TabIndex        =   43
            TabStop         =   0   'False
            Top             =   2970
            Width           =   5565
            _ExtentX        =   9816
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
            Left            =   4305
            TabIndex        =   8
            Top             =   3330
            Width           =   2130
            _ExtentX        =   3757
            _ExtentY        =   556
            Alignment       =   1
            BackColor       =   -2147483643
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
         Begin EMS.SmartTextBox txtRemark 
            Height          =   315
            Left            =   1905
            TabIndex        =   9
            Top             =   3690
            Width           =   7515
            _ExtentX        =   13256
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
         Begin EMS.SmartTextBox txtQuantity 
            Height          =   315
            Left            =   1905
            TabIndex        =   7
            Top             =   3330
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   4210752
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
         Begin EMS.SmartTextBox txtTotal 
            Height          =   315
            Left            =   7290
            TabIndex        =   52
            TabStop         =   0   'False
            Top             =   3330
            Width           =   2130
            _ExtentX        =   3757
            _ExtentY        =   556
            Alignment       =   1
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtPart_Code 
            Height          =   315
            Left            =   1905
            TabIndex        =   6
            Top             =   2970
            Width           =   1455
            _ExtentX        =   2566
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
         Begin EMS.SmartTextBox txtMakeCode 
            Height          =   315
            Left            =   1905
            TabIndex        =   5
            Top             =   2610
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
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
         Begin EMS.SmartTextBox txtMake_Name 
            Height          =   315
            Left            =   3855
            TabIndex        =   57
            TabStop         =   0   'False
            Top             =   2610
            Width           =   5565
            _ExtentX        =   9816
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
         Begin VB.Label Label17 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ยี่ห้อ "
            ForeColor       =   &H00C00000&
            Height          =   330
            Left            =   0
            TabIndex        =   55
            Top             =   2670
            Width           =   1860
         End
         Begin VB.Label Label16 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ราคารวม "
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   6180
            TabIndex        =   53
            Top             =   3390
            Width           =   1050
         End
         Begin VB.Label Label15 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวน "
            ForeColor       =   &H00C00000&
            Height          =   330
            Left            =   45
            TabIndex        =   51
            Top             =   3375
            Width           =   1815
         End
         Begin VB.Label Label14 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเหตุ "
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   15
            TabIndex        =   46
            Top             =   3735
            Width           =   1830
         End
         Begin VB.Label Label13 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ราคาต่อหน่วย "
            ForeColor       =   &H00C00000&
            Height          =   330
            Left            =   2970
            TabIndex        =   45
            Top             =   3375
            Width           =   1275
         End
         Begin VB.Label Label12 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเลขพัสดุ "
            ForeColor       =   &H00C00000&
            Height          =   330
            Left            =   30
            TabIndex        =   44
            Top             =   3015
            Width           =   1860
         End
         Begin VB.Shape Shape1 
            BackColor       =   &H00F6CB8E&
            BackStyle       =   1  'Opaque
            BorderColor     =   &H00000000&
            FillColor       =   &H00F6CB8E&
            FillStyle       =   0  'Solid
            Height          =   4080
            Left            =   0
            Top             =   0
            Width           =   11265
         End
      End
      Begin VB.Frame fraUserDate 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   330
         Left            =   135
         TabIndex        =   28
         Top             =   6300
         Width           =   11310
         Begin EMS.SmartTextBox txtUsrCreatedate 
            Height          =   315
            Left            =   3660
            TabIndex        =   29
            Top             =   0
            Width           =   1560
            _ExtentX        =   2752
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   12632256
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
            Left            =   9375
            TabIndex        =   30
            Top             =   0
            Width           =   1560
            _ExtentX        =   2752
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   12632256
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
            Left            =   780
            TabIndex        =   31
            Top             =   0
            Width           =   1560
            _ExtentX        =   2752
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   12632256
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
            Left            =   6405
            TabIndex        =   32
            Top             =   0
            Width           =   1560
            _ExtentX        =   2752
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   12632256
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
            Left            =   2490
            TabIndex        =   36
            Top             =   45
            Width           =   1140
         End
         Begin VB.Label Label9 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง "
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   -300
            TabIndex        =   35
            Top             =   45
            Width           =   1050
         End
         Begin VB.Label Label10 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้แก้ไข "
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   5325
            TabIndex        =   34
            Top             =   45
            Width           =   1050
         End
         Begin VB.Label Label11 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่แก้ไข "
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   7980
            TabIndex        =   33
            Top             =   45
            Width           =   1365
         End
      End
      Begin VB.CommandButton cmdCalen 
         Height          =   315
         Left            =   11025
         Picture         =   "frmEMSS817.frx":0708
         Style           =   1  'Graphical
         TabIndex        =   27
         TabStop         =   0   'False
         Top             =   5190
         Width           =   375
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   285
         Left            =   9735
         TabIndex        =   13
         Top             =   5205
         Width           =   1230
         _ExtentX        =   2170
         _ExtentY        =   503
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtPosition1 
         Height          =   315
         Left            =   1980
         TabIndex        =   14
         Top             =   5940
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
      Begin EMS.SmartTextBox txtPosition2 
         Height          =   315
         Left            =   5490
         TabIndex        =   15
         Top             =   5940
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
      Begin EMS.SmartTextBox txtPosition3 
         Height          =   315
         Left            =   8955
         TabIndex        =   16
         Top             =   5940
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
      Begin EMS.ComboSelect cboCommitee3 
         Height          =   315
         Left            =   8955
         TabIndex        =   62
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
         Left            =   5490
         TabIndex        =   63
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
         Left            =   1980
         TabIndex        =   64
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
      Begin VB.Label Label20 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่ง "
         ForeColor       =   &H00C00000&
         Height          =   195
         Left            =   4815
         TabIndex        =   60
         Top             =   5940
         Width           =   645
      End
      Begin VB.Label Label19 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่ง "
         ForeColor       =   &H00C00000&
         Height          =   195
         Left            =   8265
         TabIndex        =   59
         Top             =   5940
         Width           =   645
      End
      Begin VB.Label Label18 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่ง "
         ForeColor       =   &H00C00000&
         Height          =   195
         Left            =   1275
         TabIndex        =   58
         Top             =   5940
         Width           =   645
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "กรรมการ "
         ForeColor       =   &H00C00000&
         Height          =   195
         Left            =   8220
         TabIndex        =   42
         Top             =   5610
         Width           =   705
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "กรรมการ "
         ForeColor       =   &H00C00000&
         Height          =   195
         Left            =   4755
         TabIndex        =   41
         Top             =   5610
         Width           =   705
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ตรวจสอบพัสดุประจำปี "
         ForeColor       =   &H00C00000&
         Height          =   195
         Left            =   390
         TabIndex        =   40
         Top             =   5640
         Width           =   1560
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ประธานคณะกรรมการ"
         ForeColor       =   &H00C00000&
         Height          =   195
         Left            =   285
         TabIndex        =   39
         Top             =   5430
         Width           =   1530
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่จัดทำ "
         ForeColor       =   &H00C00000&
         Height          =   195
         Left            =   8955
         TabIndex        =   26
         Top             =   5220
         Width           =   735
      End
   End
End
Attribute VB_Name = "frmEMSS817"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS817"
Private Const SCREEN_ID = "EMSS817"
Private Const TITLE_NAME = "บัญชีวัสดุเครื่องจักรกล ที่ควรจำหน่าย (จน.5)"

Private Const CONST_COL_COUNT = 15
Private Const CONST_NO = 0  ' ลำดับ
Private Const CONST_MAKE_CODE = 1 ' ยี่ห้อพัสดุ
Private Const CONST_MAKE_NAME = 2 ' ชื่อยี่ห้อพัสดุ
Private Const CONST_PART_CODE = 3 ' หมายเลขพัสดุ
Private Const CONST_PART_NAME = 4 ' ชื่อพัสดุ
Private Const CONST_QUANTITY = 5 ' จำนวน
Private Const CONST_UNIT_PRICE = 6 ' ราคาต่อหน่าย
Private Const CONST_TOTAL = 7 ' ราคารวม
Private Const CONST_JN5_REMARK = 8 ' หมายเหตุ
Private Const CONST_JN5_D_ID = 9 'ID ของรายละเอียด จน.1
Private Const CONST_PART_ID = 10 ' ID พัสดุอื่นๆ
Private Const CONST_FLAG_DISPOSAL = 11 ' หมายเหตุ
Private Const CONST_MAKE_ID = 12 ' ID ยี่ห้อพัสดุ
Private Const CONST_FLAG_APPROVE = 13 ' Flag Approve
Private Const CONST_UNIT_NAME = 14
Private mCArray As CgrdArray
Private mCGridEx As CGridEX
Private rpt As clsReport
Private mArray As CgrdArray
Private mErrCode As Long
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

Private Sub cboCommitee1_Change()
   txtPosition1.Text = cboCommitee1.Text2
End Sub

Private Sub cboCommitee1_Click()
   txtPosition1.Text = cboCommitee1.Text2
End Sub

Private Sub cboCommitee2_Change()
   txtPosition2.Text = cboCommitee2.Text2
End Sub

Private Sub cboCommitee2_Click()
   txtPosition2.Text = cboCommitee2.Text2
End Sub

Private Sub cboCommitee3_Change()
   txtPosition3.Text = cboCommitee3.Text2
End Sub

Private Sub cboCommitee3_Click()
   txtPosition3.Text = cboCommitee3.Text2
End Sub

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   mScreenMasterMode.Mode = Add
   mScreenDetailMode.Mode = Initial
   Call bSetUI(mScreenMasterMode.Mode)
   Call mCArray.Clear
   Call mCGridEx.Rebind
   mLock.UnlockUI
   mblnCancelQuestion = True
   optDis(0).value = True
   mblnCancelQuestion = False
   If txtDocNo.enabled Then txtDocNo.SetFocus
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

Private Sub cmdAddDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

 mScreenDetailMode.Mode = Add
 Call ClearData_Detail
 Call Case_AddData
 Call Lock_ForEdit(True, False, True, False)
 'cmdSave.Enabled = False
 'cmdCancel.Enabled = False
 mLock.UnlockUI
 If txtMakeCode.enabled Then txtMakeCode.SetFocus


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
   cmdDeleteDetail.enabled = True
   cmdMaterial.enabled = True
   cmdMakeCode.enabled = True
   cmdEditDetail.Caption = "บันทึกรายการ"
   cmdDeleteDetail.Caption = "ยกเลิกรายการ"

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Case_AddData")
   Err.Raise gErrhandler.LastErrNo, "Case_AddData", gErrhandler.LastErrMsg
End Sub

Private Sub cmdCalen_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate)
   mLock.UnlockUI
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

   Dim blnEdit As Boolean
   Dim ErrCode As Long
   If mScreenMasterMode.Mode = Edit Then blnEdit = True Else blnEdit = False
   mScreenMasterMode.Mode = Initial
   cmdEditDetail.Caption = "แก้ไขรายการ"
   cmdDeleteDetail.Caption = "ลบรายการ"
   Call bSetUI(Initial)
   Call mCArray.Clear
   Call mCGridEx.Rebind
   If blnEdit Then
      txtDocNo.Text = mEDocNo
      If Not LoadData(ErrCode, "E", mEDocNo) Then GoTo BEFORE_EXIT
      Call Chk_Enable_Master(ErrCode)
      Call FillData
   Else
      txtDocNo.Text = ""
   End If
   mLock.UnlockUI
   If txtDocNo.enabled Then txtDocNo.SetFocus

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
   If Not CheckNotEdit(False) Then GoTo BEFORE_EXIT
   If MsgBox(GetMsg(Delete_Data_Confirm, TITLE_NAME), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   If Not Delete_ToDB Then GoTo BEFORE_EXIT
   mScreenMasterMode.Mode = Initial
   mScreenDetailMode.Mode = Initial
   Call bSetUI(mScreenMasterMode.Mode)
   Call mCArray.Clear
   Call mCGridEx.Rebind
   txtDocNo.Text = ""
   mLock.UnlockUI
   If txtDocNo.enabled Then txtDocNo.SetFocus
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
   Dim sData As String
   Dim in_JN5_ID As String
   Dim sDetailThai As String
   Dim mServiceName As String
   Delete_ToDB = False
   in_JN5_ID = Trim$(txtDocNo.tag)
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "JN5_ID", in_JN5_ID) Then GoTo BEFORE_EXIT
   mServiceName = "E8_DelJN5"
   If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   If rcode <= 0 Then
      Call GetResMsg(0, GetMsg(Delete_Data_Fail), mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
      Call EndProgram
      GoTo BEFORE_EXIT
   End If
   sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
   If val(sData) >= RET_INVALID_PRECONDITION Then
      sData = gSaSc.SASDGetValue(rcode, RET_MSG)
      sDetailThai = gSaSc.SASDGetValue(rcode, RET_MSG_TH)
      Call GetResMsg(0, GetMsg(Delete_Data_Fail, sDetailThai), sData, vbExclamation, MSG_TITLE_EXCLAMATION)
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
      cmdSave.enabled = True
      cmdCancel.enabled = True
      mScreenDetailMode.Mode = Initial
      mLock.UnlockUI
      If txtMakeCode.enabled Then txtMakeCode.SetFocus
      GoTo BEFORE_EXIT
   End If
'************** Mode Delete **********
   If grdEX.Row > 0 Then
      If mCArray.ItemCount > 0 Then
         iRow = grdEX.Row
         If MsgBox(GetMsg(Delete_Data_Confirm, "หมายเลขพัสดุ"), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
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

Private Sub cmdEdit_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If Not CheckNotEdit(True) Then GoTo BEFORE_EXIT
   mScreenMasterMode.Mode = Edit
   mScreenDetailMode.Mode = Initial
   Call bSetUI(mScreenMasterMode.Mode)
   Call Chk_Enable_Cmd_Detail
   Call FillData
   mEDocNo = Trim$(txtDocNo.Text)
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

Private Sub Chk_Enable_Cmd_Detail()
   On Error GoTo ErrHandle
   cmdAddDetail.enabled = True
   If grdEX.ItemCount > 0 Then
      cmdEditDetail.enabled = True
      cmdDeleteDetail.enabled = True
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

Private Sub Add_Data_To_Grid(ByVal blnAdd As Boolean)
   On Error GoTo ErrHandle
   Dim iRow As Long
   Dim pData(CONST_COL_COUNT - 1) As String
   pData(CONST_MAKE_ID) = Trim$(txtMakeCode.tag)
   pData(CONST_MAKE_CODE) = Trim$(txtMakeCode.Text)
   pData(CONST_MAKE_NAME) = Trim$(txtMake_Name.Text)
   pData(CONST_PART_CODE) = Trim$(txtPart_Code.Text)
   pData(CONST_PART_NAME) = Trim(txtPart_Name.Text)
   pData(CONST_QUANTITY) = Format_Number(Trim$(txtQuantity.Text), 0, True)
   pData(CONST_UNIT_PRICE) = Format_Number(Trim$(txtPrice.Text), 2, True)
   pData(CONST_TOTAL) = val(Format_Number(Trim$(pData(CONST_QUANTITY)), 0, False)) * val(Format_Number(pData(CONST_UNIT_PRICE), 2, False))
   pData(CONST_TOTAL) = Format_Number(pData(CONST_TOTAL), 2, True)
   pData(CONST_JN5_REMARK) = Trim$(txtRemark.Text)
   pData(CONST_PART_ID) = Trim$(txtPart_Code.tag)
   If blnAdd Then
      pData(CONST_NO) = grdEX.ItemCount + 1
      pData(CONST_JN5_D_ID) = ""
      pData(CONST_FLAG_DISPOSAL) = ""
      mCArray.Add pData
      mCGridEx.Rebind
      grdEX.Row = grdEX.ItemCount
   Else
      iRow = grdEX.Row
      mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_PART_CODE) = pData(CONST_PART_CODE)
      mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_PART_NAME) = pData(CONST_PART_NAME)
      mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_QUANTITY) = pData(CONST_QUANTITY)
      mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_UNIT_PRICE) = pData(CONST_UNIT_PRICE)
      mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_TOTAL) = pData(CONST_TOTAL)
      mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_JN5_REMARK) = pData(CONST_JN5_REMARK)
      mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_PART_ID) = pData(CONST_PART_ID)
      mCGridEx.Rebind
      grdEX.Row = iRow
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Add_Data_To_Grid")
   Err.Raise gErrhandler.LastErrNo, "Add_Data_To_Grid", gErrhandler.LastErrMsg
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
      If txtMakeCode.enabled Then txtMakeCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   '************** Mode Edit **********
   If Not Validate_Detail(False) Then GoTo BEFORE_EXIT
   Call Add_Data_To_Grid(False)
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

Private Function Validate_Detail(ByVal blncmdAdd As Boolean) As Boolean
   On Error GoTo ErrHandle
   Validate_Detail = False
   Dim sFormat As String
   Dim dblTotal As Double
   Dim i As Long
   If Not CheckMakeCode Then GoTo BEFORE_EXIT
   If Trim$(txtPart_Code.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "หมายเลขพัสดุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtPart_Code.enabled Then txtPart_Code.SetFocus
      GoTo BEFORE_EXIT
   Else
      If blncmdAdd Then
         If Not CheckYear Then GoTo BEFORE_EXIT
         
         For i = 1 To mCArray.ItemCount
            If Trim$(txtPart_Code.Text) = Trim$(mCArray.data(i, CONST_PART_CODE)) And _
            Trim$(txtMakeCode.Text) = Trim$(mCArray.data(i, CONST_MAKE_CODE)) And _
            Trim$(txtPrice.Text) = Trim$(mCArray.data(i, CONST_UNIT_PRICE)) Then
            Call GetResMsg(0, GetMsg(Duplicate_Data, "หมายเลขพัสดุ และราคาต่อหน่วย"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If txtPart_Code.enabled Then txtPart_Code.SetFocus
            GoTo BEFORE_EXIT
            End If
         Next
         
         If Not GetPartCode Then
            mLock.UnlockUI
            If txtPart_Code.enabled Then txtPart_Code.SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   If blncmdAdd Then
      If IsAlreadyInGrid(Trim$(txtPart_Code.Text), Trim$(txtPart_Name.Text), Trim$(txtMakeCode.Text), Trim(txtPrice.Text)) Then
         Call GetResMsg(0, GetMsg(Duplicate_Data, "พัสดุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtPart_Code.enabled Then txtPart_Code.SetFocus
         GoTo BEFORE_EXIT
      End If
   Else
      If Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_PART_CODE)) <> Trim$(txtPart_Code.Text) Then
         Call GetResMsg(0, GetMsg(edit_Data_Fail, "พัสดุเปลี่ยน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtPart_Code.enabled Then txtPart_Code.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   If Trim$(UnFormat_Number(txtQuantity.Text)) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "จำนวน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtQuantity.enabled Then txtQuantity.SetFocus
      GoTo BEFORE_EXIT
   Else
         If val(Replace(Trim$(txtQuantity.Text), ",", "")) = 0 Then
            Call GetResMsg(0, GetMsg(Invalid_Data, "จำนวน", " ต้องมีค่ามากกว่า 0"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If txtQuantity.enabled Then txtQuantity.SetFocus
            GoTo BEFORE_EXIT
         End If
         If Len(UnFormat_Number(txtQuantity.Text)) > 9 Then
            Call GetResMsg(0, GetMsg(Invalid_Data, "จำนวน", " [ตัวเลขไม่เกิน 9 หลัก]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If txtQuantity.enabled Then txtQuantity.SetFocus
            GoTo BEFORE_EXIT
         End If
   End If
   If Trim$(Replace(txtPrice.Text, ",", "")) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ราคาต่อหน่วย"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtPrice.enabled Then txtPrice.SetFocus
      GoTo BEFORE_EXIT
   Else
''      If val(Replace(Trim$(txtPrice.Text), ",", "")) = 0 Then
''         Call GetResMsg(0, GetMsg(Invalid_Data, "ราคาต่อหน่วย", " ต้องมีค่ามากกว่า 0"), , vbExclamation, MSG_TITLE_EXCLAMATION)
''         mLock.UnlockUI
''         If txtPrice.enabled Then txtPrice.SetFocus
''         GoTo BEFORE_EXIT
''      End If
      If Not CheckNumberFloating(Trim$(Replace(txtPrice.Text, ",", "")), gConstFormat_16Digit) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "ราคาต่อหน่วย", " [ตัวเลขทศนิยม 14,2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtPrice.enabled Then txtPrice.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   Call CalTotal
   If Not Check_Amount_FromService Then
      GoTo BEFORE_EXIT
   End If
   Validate_Detail = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Detail")
   Err.Raise gErrhandler.LastErrNo, "Validate_Detail", gErrhandler.LastErrMsg
End Function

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

Private Sub cmdFind_Click(Index As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If Index = 1 Then
      'frmEMSS830.Show 1
      Call ShowPopUpDocNo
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

Private Sub cmdListYearEnd_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim ErrCode As Long
   If Not CheckYear Then GoTo BEFORE_EXIT
   If Not LoadData_YearEnd(ErrCode) Then GoTo BEFORE_EXIT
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

Private Sub cmdMakeCode_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If Not CheckYear Then GoTo BEFORE_EXIT
   Call ShowPopUpMakeCode
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMakeCode_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ShowPopUpMakeCode()
   On Error GoTo ErrHandle
   Dim Frm As frmEMSS851
   Dim mCollect As clsMake
   Set Frm = New frmEMSS851
   Set mCollect = New clsMake
   Set Frm.ColClsMake = mCollect
   Frm.show vbModal
   If Frm.gConfirm Then
      Set mCollect = Frm.gClsMake
      txtMakeCode.tag = mCollect.MakeID
      txtMakeCode.Text = mCollect.MakeCode
      txtMake_Name.Text = mCollect.MakeName
      Unload Frm
      mLock.UnlockUI
      If txtMakeCode.enabled Then txtMakeCode.SetFocus
      SendKeys "{ENTER}"
   Else
      Unload Frm
   End If
BEFORE_EXIT:
   If Not mCollect Is Nothing Then Set mCollect = Nothing
   If Not Frm Is Nothing Then Set Frm = Nothing
   Exit Sub
ErrHandle:
   If Not mCollect Is Nothing Then Set mCollect = Nothing
   If Not Frm Is Nothing Then Set Frm = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpMakeCode")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpMakeCode", gErrhandler.LastErrMsg
End Sub


Private Sub cmdMaterial_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If Not CheckYear Then GoTo BEFORE_EXIT
   If Trim$(txtMakeCode.Text) <> "" Then
      If Not CheckMakeCode Then GoTo BEFORE_EXIT
   End If
   Call ShowPopUpPartCode
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMaterial_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function CheckMakeCode() As Boolean
On Error GoTo ErrHandle

CheckMakeCode = False

If Trim$(txtMakeCode.Text) = "" Then
   Call GetResMsg(0, GetMsg(Missing_Data, "ยี่ห้อ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   If txtMakeCode.enabled Then txtMakeCode.SetFocus
   GoTo BEFORE_EXIT
Else
   If Not GetMake_Code(Trim$(txtMakeCode.Text)) Then
      mLock.UnlockUI
      If txtMakeCode.enabled Then txtMakeCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
End If

CheckMakeCode = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckMakeCode")
   Err.Raise gErrhandler.LastErrNo, "CheckMakeCode", gErrhandler.LastErrMsg
End Function

Private Function GetMake_Code(ByVal sMakeCode As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pData(2) As String
Dim mServiceName As String
GetMake_Code = False

pSASD = gSaSc.SASDAlloc
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "MAKE_CODE", sMakeCode) Then GoTo BEFORE_EXIT
mServiceName = "E6_GetMake"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
   txtMake_Name.Text = ""
   Call GetResMsg(0, GetMsg(No_Data_Found, " ยี่ห้อ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

pData(0) = gSaSc.SASDGetValue(rcode, "MAKE_ID[0]")
pData(1) = gSaSc.SASDGetValue(rcode, "MAKE_CODE[0]")
pData(2) = gSaSc.SASDGetValue(rcode, "MAKE_NAME[0]")
txtMake_Name.Text = Trim$(pData(2))
txtMakeCode.tag = Trim$(pData(0))

GetMake_Code = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetMake_Code")
   Err.Raise gErrhandler.LastErrNo, "GetMake_Code", gErrhandler.LastErrMsg
End Function

Private Sub ShowPopUpPartCode()
On Error GoTo ErrHandle
Dim Frm As frmEMSS831
Dim mCollect As clsPart
Set Frm = New frmEMSS831
Set mCollect = New clsPart
Set Frm.ColClsPart = mCollect
Frm.gMakeCode = Trim$(txtMakeCode.Text)
Frm.show vbModal
If Frm.gConfirm Then
   Set mCollect = Frm.gClsPart
   txtMakeCode.Text = mCollect.MakeCode
   txtMakeCode.tag = mCollect.MakeID
   txtMake_Name.Text = mCollect.MakeName
   txtPart_Code.Text = mCollect.PartCode
   txtPart_Code.tag = mCollect.PartID
   txtPart_Name.Text = mCollect.PartName

   Unload Frm
   mLock.UnlockUI
   If txtPart_Code.enabled Then txtPart_Code.SetFocus
   SendKeys "{ENTER}"
Else
   Unload Frm
End If

BEFORE_EXIT:
   If Not mCollect Is Nothing Then Set mCollect = Nothing
   If Not Frm Is Nothing Then Set Frm = Nothing
   Exit Sub
ErrHandle:
   If Not mCollect Is Nothing Then Set mCollect = Nothing
   If Not Frm Is Nothing Then Set Frm = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpPartCode")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpPartCode", gErrhandler.LastErrMsg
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
 
 sOrg_name = "ศูนย์เครื่องจักรกล " & gUser.Org_Name & " " & gUser.Parent_Org_Name
 sOrg_name = sOrg_name & " รหัส " & gUser.Org_Code & "-" & gUser.Org_SubCode
    
    Set mClsReport = New ClsRptEMSF817
'************** load form preview *******************
    Load frmPreview
    Set mClsReport.CGridArray = mCArray
    Set mClsReport.VSPrinter = frmPreview.mSVSP
    
    Call mClsReport.AddParam(sDateTime, "datetime")
    Call mClsReport.AddParam(sOrg_name, "org_name")
    Call mClsReport.AddParam(Trim$(txtDocNo.Text), "doc_no")
    Call mClsReport.AddParam(mskDate.Text, "DOC_DATE")
    
    Call mClsReport.AddParam(Trim$(cboCommitee1.Text), "COMMITTE_1")
    Call mClsReport.AddParam(Trim$(cboCommitee2.Text), "COMMITTE_2")
    Call mClsReport.AddParam(Trim$(cboCommitee3.Text), "COMMITTE_3")
    
    Call mClsReport.AddParam(Trim$(txtPosition1.Text), "POSITION_1")
    Call mClsReport.AddParam(Trim$(txtPosition2.Text), "POSITION_2")
    Call mClsReport.AddParam(Trim$(txtPosition3.Text), "POSITION_3")
    

'************* Preview Report *********************
   If Not mClsReport.Previews(ErrCode) Then GoTo BEFORE_EXIT
'************** Show Report ************************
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

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Dim sDocNo As String
Dim ErrCode As Long

If Not Validate_Master Then GoTo BEFORE_EXIT
sDocNo = Trim$(txtDocNo.Text)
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
Call mCGridEx.Rebind
txtDocNo.Text = sDocNo
If Not LoadData(ErrCode, "E", sDocNo) Then GoTo BEFORE_EXIT
Call Chk_Enable_Master(ErrCode)
Call FillData
mLock.UnlockUI
If txtDocNo.enabled Then txtDocNo.SetFocus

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

Private Function Update_ToDB() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String, sDetailThai As String
Dim in_BUDGET_TYPE As String, in_Org_ID As String
Dim in_DOC_NO As String, in_DOC_DATE As String
Dim in_BUDGET_YEAR As String, in_FLAG_YEARLY As String
Dim in_JN5_COMMITTEE_NAME1 As String, in_JN5_COMMITTEE_NAME2 As String
Dim in_JN5_COMMITTEE_NAME3 As String, in_USER_NAME As String
Dim in_ROW_COUNT As String, in_PART_ID As String
Dim in_UNIT_PRICE As String, in_QUANTITY As String
Dim in_JN5_REMARK As String, in_JN5_ID As String
Dim i As Long, lngRowCount As Long
Dim mServiceName As String
Dim in_JN5_POSITION1 As String, in_JN5_POSITION2 As String
Dim in_JN5_POSITION3 As String
Update_ToDB = False

in_JN5_ID = Trim$(txtDocNo.tag)
in_BUDGET_TYPE = gCurrBudgetType
in_Org_ID = gUser.ORG_ID
in_DOC_NO = Trim$(txtDocNo.Text)
in_DOC_DATE = DateDMY2YMD(Trim$(mskDate.Text))
in_JN5_COMMITTEE_NAME1 = Trim$(cboCommitee1.Text)
in_JN5_COMMITTEE_NAME2 = Trim$(cboCommitee2.Text)
in_JN5_COMMITTEE_NAME3 = Trim$(cboCommitee3.Text)
in_JN5_POSITION1 = Trim$(txtPosition1.Text)
in_JN5_POSITION2 = Trim$(txtPosition2.Text)
in_JN5_POSITION3 = Trim$(txtPosition3.Text)
in_USER_NAME = Trim$(gUser.UserName)

pSASD = gSaSc.SASDAlloc
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "JN5_ID", in_JN5_ID) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_TYPE", in_BUDGET_TYPE) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_ID", in_Org_ID) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "DOC_NO", in_DOC_NO) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "DOC_DATE", in_DOC_DATE) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "JN5_COMMITTEE_NAME1", in_JN5_COMMITTEE_NAME1) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "JN5_COMMITTEE_NAME2", in_JN5_COMMITTEE_NAME2) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "JN5_COMMITTEE_NAME3", in_JN5_COMMITTEE_NAME3) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "JN5_POSITION1", in_JN5_POSITION1) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "JN5_POSITION2", in_JN5_POSITION2) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "JN5_POSITION3", in_JN5_POSITION3) Then GoTo BEFORE_EXIT

'ROW_COUNT
lngRowCount = 0
For i = 1 To mCArray.ItemCount
   If Trim$(mCArray.data(i, CONST_FLAG_DISPOSAL)) <> FLAG_Y And Trim$(mCArray.data(i, CONST_FLAG_DISPOSAL)) <> FLAG_N Then
      in_PART_ID = Trim$(mCArray.data(i, CONST_PART_ID))
      in_UNIT_PRICE = Format_Number(Trim$(mCArray.data(i, CONST_UNIT_PRICE)), 2, False)
      in_QUANTITY = Format_Number(Trim$(mCArray.data(i, CONST_QUANTITY)), 0, False)
      in_JN5_REMARK = Trim$(mCArray.data(i, CONST_JN5_REMARK))
      
      If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "PART_ID", in_PART_ID, lngRowCount) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "UNIT_PRICE", in_UNIT_PRICE, lngRowCount) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "QUANTITY", in_QUANTITY, lngRowCount) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "JN5_REMARK", in_JN5_REMARK, lngRowCount) Then GoTo BEFORE_EXIT
      lngRowCount = lngRowCount + 1
   End If
Next
If Not modUtil.SASDAddVar(gSaSc, pSASD, "ROW_COUNT", CStr(lngRowCount)) Then GoTo BEFORE_EXIT
mServiceName = "E8_UpdJN5"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
If rcode <= 0 Then
   Call GetResMsg(0, GetMsg(edit_Data_Fail), mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, RET_CODE)
If val(sData) = RET_DUPLICATE_DATA Then
   sData = gSaSc.SASDGetValue(rcode, RET_MSG)
   sDetailThai = gSaSc.SASDGetValue(rcode, RET_MSG_TH)
   Call GetResMsg(0, GetMsg(edit_Data_Fail, vbNewLine & sDetailThai), sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   sDetailThai = gSaSc.SASDGetValue(rcode, "RET_MSG_TH")
   If Len(sDetailThai) > 0 Then
      gDetail = sData
      MsgBox sDetailThai, vbExclamation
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

Private Function CheckYear() As Boolean
On Error GoTo ErrHandle

CheckYear = False

   If Trim$(txtYear.Text) = "" Then
      Call GetResMsg(ERR_CODE_DATA_NOT_NULL, "ประจำปีงบประมาณก่อน", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtYear.SetFocus
      GoTo BEFORE_EXIT
   Else
'      If Not IsNumeric(txtYear.Text) Or Len(txtYear.Text) <> 4 Or val(txtYear.Text) < 2500 Then
'         Call GetResMsg(0, GetMsg(Invalid_Data, "ประจำปีงบประมาณ", " [YYYY]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'         mLock.UnlockUI
'         txtYear.SetFocus
'         GoTo BEFORE_EXIT
'      End If
      If Not Validate_Year(txtYear, True) Then
         mLock.UnlockUI
         txtYear.SetFocus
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

Private Function GetPartCode() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pData(2) As String
Dim sPartCode As String
Dim sYear As String
Dim sMakeId As String
Dim sMsgThai As String
GetPartCode = False

sPartCode = Trim$(txtPart_Code.Text)
sYear = Trim$(txtYear.Text)
sMakeId = Trim$(txtMakeCode.tag)

pSASD = gSaSc.SASDAlloc
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "MAKE_ID", sMakeId) Then GoTo BEFORE_EXIT
If Trim$(txtPart_Code.tag) <> "" Then
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "PART_ID", Trim$(txtPart_Code.tag)) Then GoTo BEFORE_EXIT
End If
If Not modUtil.SASDAddVar(gSaSc, pSASD, "PART_CODE", sPartCode) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sYear) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
mServiceName = "E8_GetPart"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
If rcode <= 0 Then
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
   txtPart_Name.Text = ""
   Call GetResMsg(0, GetMsg(No_Data_Found, "หมายเลขพัสดุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) = RET_INVALID_PRECONDITION Or val(sData) = RET_DUPLICATE_DATA Then
   sMsgThai = gSaSc.SASDGetValue(rcode, RET_MSG_TH)
   Call GetResMsg(0, GetMsg(Invalid_Data, , " " & sMsgThai), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

pData(0) = SASDGetValue(gSaSc, rcode, "PART_ID")
pData(1) = SASDGetValue(gSaSc, rcode, "PART_CODE")
pData(2) = SASDGetValue(gSaSc, rcode, "PART_NAME")

txtPart_Code.tag = Trim$(pData(0))
txtPart_Name.Text = pData(2)
GetPartCode = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetMachine_No")
   Err.Raise gErrhandler.LastErrNo, "GetMachine_No", gErrhandler.LastErrMsg
End Function

Private Function Insert_ToDB() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim i As Long, lngRowCount As Long
Dim mServiceName As String
Dim in_BUDGET_TYPE As String, in_Org_ID As String
Dim in_DOC_NO As String, in_DOC_DATE As String
Dim in_BUDGET_YEAR As String, in_FLAG_YEARLY As String
Dim in_JN5_COMMITTEE_NAME1 As String, in_JN5_COMMITTEE_NAME2 As String
Dim in_JN5_COMMITTEE_NAME3 As String, in_USER_NAME As String
Dim in_ROW_COUNT As String, in_PART_ID As String
Dim in_UNIT_PRICE As String, in_QUANTITY As String
Dim in_JN5_REMARK As String
Dim sDetailThai As String
Dim in_JN5_POSITION1 As String, in_JN5_POSITION2 As String
Dim in_JN5_POSITION3 As String
Insert_ToDB = False

in_BUDGET_TYPE = gCurrBudgetType
in_Org_ID = gUser.ORG_ID
in_DOC_NO = Trim$(txtDocNo.Text)
in_DOC_DATE = DateDMY2YMD(Trim$(mskDate.Text))
in_BUDGET_YEAR = Trim$(txtYear.Text)
If optDis(0).value Then in_FLAG_YEARLY = FLAG_Y Else in_FLAG_YEARLY = FLAG_N
in_JN5_COMMITTEE_NAME1 = Trim$(cboCommitee1.Text)
in_JN5_COMMITTEE_NAME2 = Trim$(cboCommitee2.Text)
in_JN5_COMMITTEE_NAME3 = Trim$(cboCommitee3.Text)
in_JN5_POSITION1 = Trim$(txtPosition1.Text)
in_JN5_POSITION2 = Trim$(txtPosition2.Text)
in_JN5_POSITION3 = Trim$(txtPosition3.Text)
in_USER_NAME = Trim$(gUser.UserName)

pSASD = gSaSc.SASDAlloc
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_ID", in_Org_ID) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_TYPE", in_BUDGET_TYPE) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "DOC_NO", in_DOC_NO) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "DOC_DATE", in_DOC_DATE) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", in_BUDGET_YEAR) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "FLAG_YEARLY", in_FLAG_YEARLY) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "JN5_COMMITTEE_NAME1", in_JN5_COMMITTEE_NAME1) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "JN5_COMMITTEE_NAME2", in_JN5_COMMITTEE_NAME2) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "JN5_COMMITTEE_NAME3", in_JN5_COMMITTEE_NAME3) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "JN5_POSITION1", in_JN5_POSITION1) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "JN5_POSITION2", in_JN5_POSITION2) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "JN5_POSITION3", in_JN5_POSITION3) Then GoTo BEFORE_EXIT

'ROW_COUNT

lngRowCount = 0
For i = 1 To mCArray.ItemCount

   in_PART_ID = Trim$(mCArray.data(i, CONST_PART_ID))
   in_UNIT_PRICE = Format_Number(Trim$(mCArray.data(i, CONST_UNIT_PRICE)), 2, False)
   in_QUANTITY = Format_Number(Trim$(mCArray.data(i, CONST_QUANTITY)), 0, False)
   in_JN5_REMARK = Trim$(mCArray.data(i, CONST_JN5_REMARK))
   
   If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "PART_ID", in_PART_ID, lngRowCount) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "UNIT_PRICE", in_UNIT_PRICE, lngRowCount) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "QUANTITY", in_QUANTITY, lngRowCount) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "JN5_REMARK", in_JN5_REMARK, lngRowCount) Then GoTo BEFORE_EXIT
   lngRowCount = lngRowCount + 1
Next
If Not modUtil.SASDAddVar(gSaSc, pSASD, "ROW_COUNT", CStr(lngRowCount)) Then GoTo BEFORE_EXIT
mServiceName = "E8_InsJN5"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
If rcode <= 0 Then
   Call GetResMsg(0, GetMsg(Add_Data_Fail), mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If
sData = gSaSc.SASDGetValue(rcode, RET_CODE)
If val(sData) = RET_DUPLICATE_DATA Then
   sData = gSaSc.SASDGetValue(rcode, RET_MSG)
   sDetailThai = gSaSc.SASDGetValue(rcode, RET_MSG_TH)
   Call GetResMsg(0, GetMsg(Add_Data_Fail, vbNewLine & sDetailThai), sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
   
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   sDetailThai = gSaSc.SASDGetValue(rcode, "RET_MSG_TH")
   If Len(sDetailThai) > 0 Then
      gDetail = sData
      MsgBox sDetailThai, vbExclamation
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


Private Function Validate_Master() As Boolean
On Error GoTo ErrHandle
Dim cls As clsValidateCboOfficer
Set cls = New clsValidateCboOfficer
Validate_Master = False

If Trim$(txtDocNo.Text) = "" Then
   Call GetResMsg(0, GetMsg(Missing_Data, "เลขที่บันทึกข้อความ จน.5"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   txtDocNo.SetFocus
   GoTo BEFORE_EXIT
End If

  
If mScreenMasterMode.Mode = Add Then
'   If Trim$(txtYear.Text) = "" Then
'      Call GetResMsg(ERR_CODE_DATA_NOT_NULL, "ประจำปีงบประมาณ", , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      txtYear.SetFocus
'      GoTo BEFORE_EXIT
'   Else
'      If Not IsNumeric(txtYear.Text) Or Len(txtYear.Text) <> 4 Or val(txtYear.Text) < 2500 Then
'         Call GetResMsg(0, GetMsg(Invalid_Data, "ประจำปีงบประมาณ", " [YYYY]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'         mLock.UnlockUI
'         txtYear.SetFocus
'         GoTo BEFORE_EXIT
'      End If
'   End If
   If Not Validate_Year(txtYear, True) Then
         mLock.UnlockUI
         txtYear.SetFocus
         GoTo BEFORE_EXIT
   End If
   
   If Not optDis(0).value And Not optDis(1).value Then
      Call GetResMsg(0, GetMsg(Reguire_OptionButton, "จำหน่าย"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If optDis(0).enabled Then optDis(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
End If


If mskDate.Text = gConstMskDate Then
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
   Call GetResMsg(0, GetMsg(Missing_Data, "ประธานคณะกรรมการตรวจสอบพัสดุประจำปี"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   cboCommitee1.SetFocus
   GoTo BEFORE_EXIT
End If

If Trim$(txtPosition1.Text) = "" Then
   Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่งประธานคณะกรรมการตรวจสอบพัสดุประจำปี"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   txtPosition1.SetFocus
   GoTo BEFORE_EXIT
End If

If Trim$(cboCommitee2.Text) = "" Then
   Call GetResMsg(0, GetMsg(Missing_Data, "กรรมการ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   cboCommitee2.SetFocus
   GoTo BEFORE_EXIT
End If

If Trim$(txtPosition2.Text) = "" Then
   Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่งกรรมการ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   txtPosition2.SetFocus
   GoTo BEFORE_EXIT
End If


If Trim$(cboCommitee3.Text) = "" Then
   Call GetResMsg(0, GetMsg(Missing_Data, "กรรมการ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   cboCommitee3.SetFocus
   GoTo BEFORE_EXIT
End If

If Trim$(cboCommitee1.Text) = Trim$(cboCommitee2.Text) Then
   Call GetResMsg(0, "ข้อมูลไม่ถูกต้องชื่อประธานคณะกรรมการและกรรมการซ้ำ", , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   cboCommitee2.SetFocus
   GoTo BEFORE_EXIT
End If

If Trim$(cboCommitee1.Text) = Trim$(cboCommitee3.Text) Then
   Call GetResMsg(0, "ข้อมูลไม่ถูกต้องชื่อประธานคณะกรรมการและกรรมการซ้ำ", , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   cboCommitee3.SetFocus
   GoTo BEFORE_EXIT
End If

If Trim$(cboCommitee2.Text) = Trim$(cboCommitee3.Text) Then
   Call GetResMsg(0, "ข้อมูลไม่ถูกต้องชื่อกรรมการซ้ำ", , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   cboCommitee2.SetFocus
   GoTo BEFORE_EXIT
End If

If Trim$(txtPosition3.Text) = "" Then
   Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่งกรรมการ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   txtPosition3.SetFocus
   GoTo BEFORE_EXIT
End If

If Not CheckDataInGrid Then GoTo BEFORE_EXIT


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

If mCArray.ItemCount < 1 Then
   Call GetResMsg(0, GetMsg(Require_Data_InGrid, "พัสดุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   If grdEX.enabled Then grdEX.SetFocus
   GoTo BEFORE_EXIT
End If

CheckDataInGrid = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckDataInGrid")
   Err.Raise gErrhandler.LastErrNo, "CheckDataInGrid", gErrhandler.LastErrMsg
End Function


Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   'frmEMSS830.Show 1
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
    frmMain.lblScreenName.Caption = TITLE_NAME
    frmMain.cStatusBar1.FormNo = SCREEN_ID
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
   If Not frmEMSS817 Is Nothing Then Set frmEMSS817 = Nothing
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
   Call InitForm_Style(Me, True, True, True)

   Call bSetUI(mScreenMasterMode.Mode)
   Call initGrid
   
   If gCboOfficer Is Nothing Then GoTo BEFORE_EXIT
   
   cboCommitee1.Clone = gCboOfficer
   cboCommitee2.Clone = gCboOfficer
   cboCommitee3.Clone = gCboOfficer
   
   cboCommitee1.LockLevel = cbsOffice
   cboCommitee2.LockLevel = cbsOffice
   cboCommitee3.LockLevel = cbsOffice
   
   Shape1.FillColor = COLOR_TAB_PANEL
   optDis(0).BackColor = &HFFFFFF
   optDis(1).BackColor = &HFFFFFF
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
'   Call SetTagPermission(Me, mOBJECT_CODE, True)
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ControlPermission")
   Err.Raise gErrhandler.LastErrNo, "ControlPermission", gErrhandler.LastErrMsg
End Function

Private Sub ShowPopUpDocNo()
On Error GoTo ErrHandle

Dim sJN_ID As String, sDoc_Date As String
Dim sDOC_NO As String
Dim sUsrCreate As String, sUsrCreateDate As String
Dim sUsrUpdate As String, sUsrUpdateDate As String
Dim ErrCode As Long
Dim FrmPopUp As frmEMSS830

Set FrmPopUp = New frmEMSS830
    FrmPopUp.gORG_ID = gUser.ORG_ID
    FrmPopUp.gCase = gConstCaseJN5
    FrmPopUp.gService_Option = "JN5"
Load FrmPopUp

FrmPopUp.show vbModal
If FrmPopUp.gConfirm Then
   sJN_ID = FrmPopUp.gJN5_ID
   sDOC_NO = FrmPopUp.gDOC_NO
   sDoc_Date = FrmPopUp.gDOC_DATE
   sUsrCreate = FrmPopUp.gCREATE_USER
   sUsrCreateDate = FrmPopUp.gCREATE_DATETIME
   sUsrUpdate = FrmPopUp.gUPDATE_USER
   sUsrUpdateDate = FrmPopUp.gUPDATE_DATETIME
   Unload FrmPopUp
   Me.MousePointer = 11
   Screen.MousePointer = 11
   Call bSetUI(mScreenMasterMode.Mode)
   txtDocNo.Text = sDOC_NO
   If Not LoadData(ErrCode, "S", sJN_ID) Then GoTo BEFORE_EXIT
   Call Chk_Enable_Master(ErrCode)
   Call FillData
   If optDis(0).value Then
      txtQuantity.enabled = False
   Else
      txtQuantity.enabled = True
   End If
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

   txtMakeCode.tag = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_MAKE_ID))
   txtMakeCode.Text = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_MAKE_CODE))
   txtMake_Name.Text = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_MAKE_NAME))
   txtPart_Code.Text = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_PART_CODE))
   txtPart_Code.tag = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_PART_ID))
   txtPart_Name.Text = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_PART_NAME))
   txtQuantity.Text = Format_Number(Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_QUANTITY)), 0, True)
   txtPrice.Text = Format_Number(Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_UNIT_PRICE)), 2, True)
   txtTotal.Text = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_TOTAL))
   txtRemark.Text = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_JN5_REMARK))
   
   If mScreenMasterMode.Mode <> Initial Then
       If Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_FLAG_DISPOSAL)) = FLAG_Y Or Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_FLAG_DISPOSAL)) = FLAG_N Then
         Call Lock_ForEdit(False, True, False) ' can't Edit
       Else
         Call Lock_ForEdit(True, True, False, True)  ' can Edit
       End If
   Else
       Call Lock_ForEdit(False, False)
   End If
   
   If optDis(0).value Then
      cmdDeleteDetail.enabled = False
      cmdAddDetail.enabled = False
   End If
Else
     
     Call ClearData_Detail
     If mScreenMasterMode.Mode <> Initial Then
         Call Lock_ForEdit(False, True)
     Else
         Call Lock_ForEdit(False, False)
     End If
       
   If optDis(0).value Then
      cmdDeleteDetail.enabled = False
      cmdAddDetail.enabled = False
   End If
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData")
   Err.Raise gErrhandler.LastErrNo, "FillData", gErrhandler.LastErrMsg
End Sub

Private Sub ClearData_Detail()
On Error GoTo ErrHandle
   
   txtMakeCode.Text = ""
   txtMakeCode.tag = ""
   txtMake_Name.Text = ""
   txtPart_Code.Text = ""
   txtPart_Code.tag = ""
   txtPart_Name.Text = ""
   txtQuantity.Text = ""
   txtPrice.Text = ""
   txtTotal.Text = ""
   txtRemark.Text = ""


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearData_Detail")
   Err.Raise gErrhandler.LastErrNo, "ClearData_Detail", gErrhandler.LastErrMsg
End Sub

Private Sub Lock_ForEdit(blnLock As Boolean, ByVal EnabledCmdAdd As Boolean, Optional ByVal blnFind As Boolean = True, Optional ByVal blnLockPartID As Boolean = True)
On Error GoTo ErrHandle

cmdAddDetail.enabled = EnabledCmdAdd
If optDis(0).value Then
   txtQuantity.enabled = False
End If
If Not blnLock Then
   cmdDeleteDetail.enabled = False
   cmdEditDetail.enabled = False
   cmdMaterial.enabled = False
   cmdMakeCode.enabled = False
   txtMakeCode.Locked = True: txtMakeCode.TabStop = False
   txtPart_Code.Locked = True: txtPart_Code.TabStop = False
   txtQuantity.Locked = True: txtQuantity.TabStop = False
   txtPrice.Locked = True: txtPrice.TabStop = False
   txtRemark.Locked = True: txtRemark.TabStop = False
Else
   cmdDeleteDetail.enabled = True
   cmdEditDetail.enabled = True
   cmdMaterial.enabled = blnFind
   cmdMakeCode.enabled = blnFind
   If blnLockPartID Then
      txtMakeCode.Locked = True: txtMakeCode.TabStop = False
      txtPart_Code.Locked = True: txtPart_Code.TabStop = False
   Else
      txtPart_Code.Locked = False: txtPart_Code.TabStop = True
      txtMakeCode.Locked = False: txtMakeCode.TabStop = True
   End If
   txtQuantity.Locked = False: txtQuantity.TabStop = True
   txtPrice.Locked = False: txtPrice.TabStop = True
   txtRemark.Locked = False: txtRemark.TabStop = True
   
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Lock_ForEdit")
   Err.Raise gErrhandler.LastErrNo, "Lock_ForEdit", gErrhandler.LastErrMsg
End Sub


Private Sub Chk_Enable_Master(ByVal ErrCode As Long)
On Error GoTo ErrHandle

If ErrCode = ERR_CODE_NO_DATA Then
   cmdAdd.enabled = cBoolTag(cmdAdd.tag)    'True
   cmdEdit.enabled = False
   cmdDelete.enabled = False
   cmdPrint.enabled = False
   cmdSearch.enabled = cBoolTag(cmdSearch.tag)   'True
   cmdEdit.Visible = False
   cmdDelete.Visible = False
   cmdPrint.Visible = False
   cmdSearch.Visible = True
   cmdAdd.Visible = True
Else
   cmdAdd.enabled = cBoolTag(cmdAdd.tag)  'True
   cmdEdit.enabled = cBoolTag(cmdEdit.tag)   'True
   cmdDelete.enabled = cBoolTag(cmdDelete.tag)     '  True
   cmdPrint.enabled = cBoolTag(cmdPrint.tag)   'True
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


Private Function LoadData(ByRef ErrCode As Long, ByVal sServiceOption As String, sCode As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim pData() As String
Dim sFlag As String, sMskDate As String
Dim sUsrCreate As String, sUsrCreateDate As String
Dim sUsrUpdate As String, sUsrUpdateDate As String
Dim sTemp As String
Dim i As Long
LoadData = False
mCArray.Clear
mCGridEx.DataClear

pSASD = gSaSc.SASDAlloc
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", sServiceOption) Then GoTo BEFORE_EXIT

If sServiceOption = "S" Then
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "JN5_ID", sCode) Then GoTo BEFORE_EXIT
Else
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "DOC_NO", sCode) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
End If
mServiceName = "E8_GetJN5"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
sData = gSaSc.SASDGetValue(rcode, RET_CODE)
If val(sData) = RET_DATA_NOT_FOUND Then
   mCGridEx.Rebind
   LoadData = True
   ErrCode = ERR_CODE_NO_DATA
   Call GetResMsg(0, GetMsg(No_Data_Found, "เลขที่บันทึกข้อความ จน.5"), , vbInformation, MSG_TITLE_INFORMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

txtDocNo.tag = SASDGetValue(gSaSc, rcode, "JN5_ID")
txtYear.Text = SASDGetValue(gSaSc, rcode, "BUDGET_YEAR")

sTemp = ""
sTemp = SASDGetValue(gSaSc, rcode, "JN5_COMMITTEE_NAME1")
cboCommitee1.Text = sTemp

sTemp = ""
sTemp = SASDGetValue(gSaSc, rcode, "JN5_COMMITTEE_NAME2")
cboCommitee2.Text = sTemp

sTemp = ""
sTemp = SASDGetValue(gSaSc, rcode, "JN5_COMMITTEE_NAME3")
cboCommitee3.Text = sTemp

txtPosition1.Text = SASDGetValue(gSaSc, rcode, "JN5_POSITION1")
txtPosition2.Text = SASDGetValue(gSaSc, rcode, "JN5_POSITION2")
txtPosition3.Text = SASDGetValue(gSaSc, rcode, "JN5_POSITION3")
sUsrCreate = SASDGetValue(gSaSc, rcode, "JN5_CREATE_USER")
sUsrCreateDate = SASDGetValue(gSaSc, rcode, "JN5_CREATE_DATETIME")
sUsrUpdate = SASDGetValue(gSaSc, rcode, "JN5_UPDATE_USER")
sUsrUpdateDate = SASDGetValue(gSaSc, rcode, "JN5_UPDATE_DATETIME")
txtUsrCreate.Text = sUsrCreate
txtUsrCreatedate.Text = ThaiDate(sUsrCreateDate)
txtUsrUpdate.Text = sUsrUpdate
txtUsrUpdateDate.Text = ThaiDate(sUsrUpdateDate)

sMskDate = SASDGetValue(gSaSc, rcode, "DOC_DATE")
If sMskDate <> "" Then
   mskDate.Text = ThaiDate(sMskDate, True)
Else
   mskDate.Text = gConstMskDate
End If

sFlag = SASDGetValue(gSaSc, rcode, "FLAG_YEARLY")
If sFlag = FLAG_Y Then
   mLock.UnlockUI
   mblnCancelQuestion = True
   optDis(0).value = True
   mblnCancelQuestion = False
   mLock.LockUI
Else
   mLock.UnlockUI
   mblnCancelQuestion = True
   optDis(1).value = True
   mblnCancelQuestion = False
   mLock.LockUI
End If

sData = gSaSc.SASDGetValue(rcode, ROW_COUNT)
Rowcount = val(sData)
ReDim pData(CONST_COL_COUNT - 1) As String

For i = 0 To Rowcount - 1

   pData(CONST_NO) = i + 1
   
   pData(CONST_MAKE_ID) = SASDGetValue_Array(gSaSc, rcode, "MAKE_ID", i)
   pData(CONST_MAKE_CODE) = SASDGetValue_Array(gSaSc, rcode, "MAKE_CODE", i)
   pData(CONST_MAKE_NAME) = SASDGetValue_Array(gSaSc, rcode, "MAKE_NAME", i)
   pData(CONST_PART_CODE) = SASDGetValue_Array(gSaSc, rcode, "PART_CODE", i)
   pData(CONST_PART_NAME) = SASDGetValue_Array(gSaSc, rcode, "PART_NAME", i)
   pData(CONST_QUANTITY) = Format_Number(SASDGetValue_Array(gSaSc, rcode, "QUANTITY", i), 0, True)
   pData(CONST_UNIT_PRICE) = Format_Number(SASDGetValue_Array(gSaSc, rcode, "UNIT_PRICE", i), 2, True)
   pData(CONST_JN5_REMARK) = SASDGetValue_Array(gSaSc, rcode, "JN5_REMARK", i)
   pData(CONST_JN5_D_ID) = SASDGetValue_Array(gSaSc, rcode, "JN5_D_ID", i)
   pData(CONST_PART_ID) = SASDGetValue_Array(gSaSc, rcode, "PART_ID", i)
   pData(CONST_FLAG_DISPOSAL) = SASDGetValue_Array(gSaSc, rcode, "FLAG_DISPOSAL", i)
   pData(CONST_TOTAL) = val(Format_Number(pData(CONST_QUANTITY), 0, False)) * val(Format_Number(pData(CONST_UNIT_PRICE), 2, False))
   pData(CONST_TOTAL) = Format_Number(pData(CONST_TOTAL), 2, True)
   pData(CONST_FLAG_APPROVE) = SASDGetValue_Array(gSaSc, rcode, "FLAG_APPROVE", i)
   pData(CONST_UNIT_NAME) = SASDGetValue_Array(gSaSc, rcode, "UNIT_NAME", i)
   
   mCArray.Add pData

Next

mCGridEx.Rebind

LoadData = True


BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function


Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Call Grid_Init_Default(grdEX, False, True, True)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "ยี่ห้อ", 2, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "ชื่อยี่ห้อ", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "หมายเลขพัสดุ", 2, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "ชื่อพัสดุ", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน", 2, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "ราคาต่อหน่วย", 2, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคารวม", 2, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุ", 4, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "JN5_D_ID", 0, jgexAlignCenter, jgexNoButton, , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PART_ID", 0, jgexAlignCenter, jgexNoButton, , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "FLAG_DISPOSAL", 0, jgexAlignCenter, jgexNoButton, , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "MAKE_ID", 0, jgexAlignCenter, jgexNoButton, , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "FLAG_APPROVE", 0, jgexAlignCenter, jgexNoButton, , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UNIT_NAME", 0, jgexAlignCenter, jgexNoButton, , False)

m_TotalWidth = 16

Call CrateGrid(grdEX, m_GXColumns, m_TotalWidth)

Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray
Call mCArray.init(CONST_COL_COUNT)
Call mCGridEx.InitObject(grdEX, mCArray, , False)

mCGridEx.AutoSortColumn = False
mCGridEx.NotColumnResize = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function bSetUI(ByVal enScrMode As Enum_ScrMode) As Boolean
On Error GoTo ErrHandle
Dim UI As control
   Select Case enScrMode
      Case Enum_ScrMode.Initial
         cmdAdd.enabled = cBoolTag(cmdAdd.tag)  'True
         cmdEdit.enabled = False
         cmdDelete.enabled = False: cmdSearch.enabled = False
         cmdPrint.enabled = False
         cmdAdd.Visible = True: cmdEdit.Visible = False
         cmdDelete.Visible = False: cmdSearch.Visible = True
         cmdPrint.Visible = False: cmdSave.Visible = False
         cmdCancel.Visible = False: cmdExit.Visible = True
         For Each UI In Controls
            If TypeOf UI Is SmartTextBox Then
               If UI.name <> txtDocNo.name Then
                  UI.Locked = True
                  UI.TabStop = False
                  UI.Text = ""
                  UI.tag = ""
               End If
               If UI.name = txtPosition1.name Or UI.name = txtPosition2.name Or UI.name = txtPosition3.name Then
                  UI.enabled = False
               End If
            ElseIf TypeOf UI Is OptionButton Then
               UI.enabled = False
            ElseIf TypeOf UI Is ComboSelect Then
                  UI.Locked = True
                  UI.enabled = False
                  UI.Text = ""
            ElseIf TypeOf UI Is MaskEdBox Then
               UI.enabled = False
               If UI.name = mskDate.name Then
                  UI.Text = gConstMskDate
                  UI.tag = ""
               End If
            ElseIf TypeOf UI Is CommandButton Then
               If UI.name = cmdAdd.name Or UI.name = cmdExit.name Or UI.name = cmdSearch.name Then
                  UI.enabled = cBoolTag(UI.tag)   'True
               ElseIf UI.name = cmdExit.name Then
                  UI.enabled = True
               ElseIf UI.name = "cmdFind" Then
                  If UI.Index = 1 Then
                     UI.enabled = cBoolTag(UI.tag)   'True
                  Else
                     UI.enabled = False
                  End If
               Else
                  UI.enabled = False
               End If
            End If
         Next
         optDis(0).value = False
         optDis(1).value = False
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
               If UI.name <> txtUsrCreate.name And UI.name <> txtUsrCreatedate.name And _
                  UI.name <> txtUsrUpdate.name And UI.name <> txtUsrUpdateDate.name And _
                  UI.name <> txtPart_Name.name And UI.name <> txtTotal.name And _
                  UI.name <> txtMakeCode.name And UI.name <> txtMake_Name.name And _
                  UI.name <> txtPart_Code.name And UI.name <> txtPart_Name.name And _
                  UI.name <> txtQuantity.name And UI.name <> txtPrice.name And _
                  UI.name <> txtRemark.name Then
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
                If UI.name = txtPosition1.name Or UI.name = txtPosition2.name Or UI.name = txtPosition3.name Then
                  UI.enabled = True
               End If
            ElseIf TypeOf UI Is OptionButton Then
               UI.enabled = True
            ElseIf TypeOf UI Is MaskEdBox Then
               UI.enabled = True
               If UI.name = mskDate.name Then
                  UI.Text = gConstMskDate
                  UI.tag = ""
               End If
            ElseIf TypeOf UI Is ComboSelect Then
                  UI.Locked = False
                  UI.enabled = True
                  UI.Text = ""
            ElseIf TypeOf UI Is CommandButton Then
               If UI.name = cmdSave.name Or UI.name = cmdCancel.name Or UI.name = cmdCalen.name Or UI.name = cmdAddDetail.name Then
                  UI.enabled = True
               ElseIf UI.name = "cmdFind" Then
                  If UI.Index = 0 Then
                     UI.enabled = False
                  Else
                     UI.enabled = False
                  End If
               ElseIf UI.name = cmdMaterial.name Or UI.name = cmdMakeCode.name Then
                  UI.enabled = False
               Else
                  UI.enabled = False
               End If
            End If
         Next
         optDis(0).value = False
         optDis(1).value = False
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
               If UI.name <> txtUsrCreate.name And UI.name <> txtUsrCreatedate.name And _
                  UI.name <> txtUsrUpdate.name And UI.name <> txtUsrUpdateDate.name And _
                  UI.name <> txtYear.name And UI.name <> txtMake_Name.name And _
                  UI.name <> txtPart_Name.name And UI.name <> txtTotal.name Then
                     UI.Locked = False
                     UI.TabStop = True
               Else
                  UI.Locked = True
                  UI.TabStop = False
               End If
               If UI.name = txtPosition1.name Or UI.name = txtPosition2.name Or UI.name = txtPosition3.name Then
                  UI.enabled = True
               End If
            ElseIf TypeOf UI Is OptionButton Then
               UI.enabled = False
            ElseIf TypeOf UI Is ComboSelect Then
                  UI.Locked = False
                  UI.enabled = True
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
               ElseIf UI.name = cmdMaterial.name Or UI.name = cmdMakeCode.name Then
                  UI.enabled = True
               Else
                  UI.enabled = False
               End If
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
   If mScreenDetailMode.Mode <> Add Then
      Call FillData
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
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

Private Sub mskDate_GotFocus()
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

Private Sub optDis_Click(Index As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If Index = 0 Then
      If Not mblnCancelQuestion Then
         If MsgBox("ต้องการเปลี่ยนเป็นจำหน่าย ประจำปีหรือไม่", vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
            optDis(1).value = True
            GoTo BEFORE_EXIT
         End If
         mCArray.Clear
         mCGridEx.Rebind
         cmdEditDetail.Caption = "แก้ไขรายการ"
         cmdDeleteDetail.Caption = "ลบรายการ"
         Call ClearData_Detail
         Call FillData
         mScreenDetailMode.Mode = Initial
         cmdSave.enabled = True
      End If

      If mScreenMasterMode.Mode = Add Then
         cmdListYearEnd.enabled = True
         cmdAddDetail.enabled = False
         cmdEditDetail.enabled = False
         cmdDeleteDetail.enabled = False
         'Call Lock_ForEdit(False)
         txtQuantity.enabled = False
      End If
   ElseIf Index = 1 Then
      If Not mblnCancelQuestion Then
         If MsgBox("ต้องการเปลี่ยนเป็นจำหน่าย ระหว่างปีหรือไม่", vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
            optDis(0).value = True
            GoTo BEFORE_EXIT
         End If
         Call ClearData_Detail
         mCArray.Clear
         mCGridEx.Rebind
         cmdAddDetail.enabled = True
      End If
      
      If mScreenMasterMode.Mode = Add Then
         cmdListYearEnd.enabled = False
         txtQuantity.enabled = True
      End If
   End If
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

Private Sub txtDocNo_Change()
On Error GoTo ErrHandle

If mScreenMasterMode.Mode = Initial Then
   Call bSetUI(mScreenMasterMode.Mode)
   If mCArray.ItemCount > 0 Then
      Call mCArray.Clear
      Call mCGridEx.Rebind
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
Dim ErrCode As Long

If KeyCode = vbKeyReturn Then
   If mScreenMasterMode.Mode = Initial Then
      If Trim$(txtDocNo.Text) = "" Then
         'SendKeys "{TAB}"
      Else
         If Not (cmdSearch.enabled Or cBoolTag(cmdSearch.tag)) Then
            Call ShowMsgbox_NoPermission(TITLE_NAME)
            GoTo BEFORE_EXIT
         End If
         Call bSetUI(mScreenMasterMode.Mode)
         sCode = Trim$(txtDocNo.Text)
         If Not LoadData(ErrCode, "E", sCode) Then GoTo BEFORE_EXIT
            Call Chk_Enable_Master(ErrCode)
            Call FillData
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

Private Function CheckNotEdit(ByVal blnEdit As Boolean) As Boolean
On Error GoTo ErrHandle
Dim sMsgBox As String
CheckNotEdit = False
If blnEdit Then
   sMsgBox = "ไม่สามารถแก้ไขเนื่องจากอนุมัติไปแล้ว"
Else
   sMsgBox = "ไม่สามารถลบได้เนื่องจากอนุมัติไปแล้ว"
End If

If Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_FLAG_APPROVE)) <> "" Then
   Call GetResMsg(0, sMsgBox, , vbInformation, MSG_TITLE_INFORMATION)
   GoTo BEFORE_EXIT
End If

CheckNotEdit = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckNotEdit")
   Err.Raise gErrhandler.LastErrNo, "CheckNotEdit", gErrhandler.LastErrMsg
End Function


Private Sub txtMakeCode_Change()
On Error GoTo ErrHandle

txtMake_Name.Text = ""
txtPart_Code.Text = ""
txtPart_Code.tag = ""
txtPart_Name.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMakeCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMakeCode_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtMakeCode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMakeCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtmakeCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

If KeyCode = vbKeyReturn Then
   If Trim$(txtMakeCode.Text) <> "" Then
         If Not CheckYear Then GoTo BEFORE_EXIT
         If Not GetMake_Code(Trim$(txtMakeCode.Text)) Then GoTo BEFORE_EXIT
   End If
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtMakeCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPart_Code_Change()
On Error GoTo ErrHandle

txtPart_Code.tag = ""
txtPart_Name.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPart_Code_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPart_Code_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtPart_Code)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPart_Code_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPart_Code_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

If KeyCode = vbKeyReturn Then
   If Trim$(txtPart_Code.Text) <> "" Then
         If Not CheckYear Then GoTo BEFORE_EXIT
         If Not CheckMakeCode Then GoTo BEFORE_EXIT
         If Not GetPartCode Then GoTo BEFORE_EXIT
   End If
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtPart_Code_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPosition1_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtPosition1)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPosition1_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPosition2_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtPosition2)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPosition2_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPosition3_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtPosition3)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPosition3_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPrice_GotFocus()
On Error GoTo ErrHandle

Call SetReplaceFormatNumberTextBox(txtPrice, 2, False)
Call SetHighLightTextBox(txtPrice)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPrice_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPrice_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call CalTotal

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtPrice_KeyUp")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub CalTotal()
On Error GoTo ErrHandle

Dim dblTotal As Double

If (Trim(txtPrice.Text) = "") Then
   Call SetReplaceFormatNumberTextBox(txtPrice, 2, False)
End If

dblTotal = val(UnFormat_Number(txtQuantity.Text)) * val(UnFormat_Number(txtPrice.Text))
txtTotal.Text = Format_Number(CStr(dblTotal), 2, True)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalTotal")
   Err.Raise gErrhandler.LastErrNo, "CalTotal", gErrhandler.LastErrMsg
End Sub

Private Sub txtPrice_LostFocus()
On Error GoTo ErrHandle

Call SetReplaceFormatNumberTextBox(txtPrice, 2, True)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPrice_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtQuantity_GotFocus()
On Error GoTo ErrHandle

Call SetReplaceFormatNumberTextBox(txtQuantity, 0, False)
Call SetHighLightTextBox(txtQuantity)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtQuantity_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtQuantity_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call CalTotal

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtQuantity_KeyUp")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtQuantity_LostFocus()
On Error GoTo ErrHandle

Call SetReplaceFormatNumberTextBox(txtQuantity, 0, True)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtQuantity_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtReMark_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtRemark)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRemark_GotFocus")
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
      If Not optDis(0).enabled And Not optDis(1).enabled Then
         If optDis(0).value Then
            cmdListYearEnd.enabled = True
         End If
         optDis(0).enabled = True
         optDis(1).enabled = True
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

Public Sub cmdList_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim ErrCode As Long
If Not CheckYear Then GoTo BEFORE_EXIT
If Not LoadData_YearEnd(ErrCode) Then GoTo BEFORE_EXIT
'If ErrCode <> ERR_CODE_NO_DATA Then
   'cmdList.Enabled = False
   'optDailyYear.Enabled = False
   'optBetweenYear.Enabled = False
'End If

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

Private Function LoadData_YearEnd(ByRef ErrCode As Long) As Boolean
Const CS_PART_AUDIT_D_ID = 0
Const CS_PART_AUDIT_ID = 1
Const CS_PART_ID = 2
Const CS_PART_CODE = 3
Const CS_PART_NAME = 4
Const CS_MAKE_ID = 5
Const CS_MAKE_CODE = 6
Const CS_MAKE_NAME = 7
Const CS_UNIT_ID = 8
Const CS_UNIT_CODE = 9
Const CS_UNIT_SHORT_NAME = 10
Const CS_PART_TYPE_ID = 11
Const CS_PART_TYPE_CODE = 12
Const CS_PART_TYPE_NAME = 13
Const CS_REMAIN_QTY = 14
Const CS_PRICE = 15
Const CS_TOTAL_PRICE = 16
Const CS_STATUS_A = 17
Const CS_STATUS_B = 18
Const CS_STATUS_C = 19
Const CS_STATUS_D = 20
Const CS_STATUS_E = 21
Const CS_STATUS_F = 22
Const CS_REMARK = 23

On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String, sMsgThai As String
Dim pData() As String
Dim pData2() As String
Dim sYear As String
Dim i As Long
LoadData_YearEnd = False
Dim blnCheckAct3 As Boolean
Dim blnCheckAct6 As Boolean
Dim lngResult As Long
Dim totalPrice As Double
Dim price As Double
Dim quantity As Long

'mCArray.Clear
'mCGridEx.DataClear

sYear = val(val(Trim$(txtYear.Text)) - 1)

pSASD = gSaSc.SASDAlloc
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", "X") Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sYear) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
mServiceName = "E7_GetYearEnd"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
If rcode <= 0 Then
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
   LoadData_YearEnd = True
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
Rowcount = val(sData)
ReDim pData(CONST_COL_COUNT - 1) As String

cboCommitee1.Text = gSaSc.SASDGetValue(rcode, "COMMITTEE1_NAME")
cboCommitee2.Text = gSaSc.SASDGetValue(rcode, "COMMITTEE2_NAME")
cboCommitee3.Text = gSaSc.SASDGetValue(rcode, "COMMITTEE3_NAME")

txtPosition1.Text = gSaSc.SASDGetValue(rcode, "COMMITTEE1_POS")
txtPosition2.Text = gSaSc.SASDGetValue(rcode, "COMMITTEE2_POS")
txtPosition3.Text = gSaSc.SASDGetValue(rcode, "COMMITTEE3_POS")

For i = 0 To Rowcount - 1
   pData2 = Split(SASDGetValue_Array(gSaSc, rcode, "RECORD", i), "|")
   If Not IsAlreadyInGrid(Trim$(pData2(CS_PART_CODE)), Trim$(pData2(CS_PART_NAME)), Trim$(pData2(CS_MAKE_CODE)), Format_Number(Trim(pData2(CS_PRICE)), 2, True)) Then
      pData(CONST_NO) = i + 1
      pData(CONST_MAKE_CODE) = pData2(CS_MAKE_CODE)
      pData(CONST_MAKE_NAME) = pData2(CS_MAKE_NAME)
      pData(CONST_PART_CODE) = pData2(CS_PART_CODE)
      pData(CONST_PART_NAME) = pData2(CS_PART_NAME)
      
      price = val(pData2(CS_PRICE))
      quantity = val(pData2(CS_STATUS_B))
      
      pData(CONST_QUANTITY) = pData2(CS_STATUS_B)
      pData(CONST_UNIT_PRICE) = pData2(CS_PRICE)
      
      pData(CONST_TOTAL) = pData2(CS_STATUS_B) * pData2(CS_PRICE)
      
'      pData(CONST_TOTAL) = quantity * price
           
      pData(CONST_QUANTITY) = Format_Number(pData(CONST_QUANTITY), 0, True)
      pData(CONST_UNIT_PRICE) = Format_Number(pData(CONST_UNIT_PRICE), 2, True)
      pData(CONST_TOTAL) = Format_Number(pData(CONST_TOTAL), 2, True)
      
      pData(CONST_JN5_REMARK) = ""
      pData(CONST_JN5_D_ID) = ""
      pData(CONST_PART_ID) = pData2(CS_PART_ID)
      pData(CONST_MAKE_ID) = pData2(CS_MAKE_ID)
      pData(CONST_FLAG_APPROVE) = ""
      pData(CONST_UNIT_NAME) = pData2(CS_UNIT_SHORT_NAME)
      mCArray.Add pData
   End If
Next

mCGridEx.Rebind
grdEX.Row = grdEX.ItemCount - Rowcount + 1
Call FillData

LoadData_YearEnd = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData_Audit")
   Err.Raise gErrhandler.LastErrNo, "LoadData_Audit", gErrhandler.LastErrMsg
End Function

Private Function IsAlreadyInGrid(ByVal PartCode As String, ByVal PartName As String, ByVal MakeCode As String, ByVal UnitPrice As String) As Boolean
   Dim i As Long
   For i = 1 To mCArray.ItemCount
      If PartCode = Trim$(mCArray.data(i, CONST_PART_CODE)) And PartName = Trim$(mCArray.data(i, CONST_PART_NAME)) And MakeCode = Trim$(mCArray.data(i, CONST_MAKE_CODE)) And UnitPrice = Trim$(mCArray.data(i, CONST_UNIT_PRICE)) Then
         IsAlreadyInGrid = True
         Exit For
      End If
   Next
End Function

Private Function Check_Amount_FromService() As Boolean
On Error GoTo ErrHandle
Const CONST_REMAIN_QTY = 10
Dim mServiceName As String
Dim pSASD As Long
Dim rcode As Long
Dim in_Org_ID As String
Dim in_BUDGET_TYPE As String
Dim in_PART_CODE As String

Dim bEOF As Boolean
Dim sData As String
Dim nRows As Long
Dim nCols As Long
Dim icols As Long
Dim out_ORG_ID As String
Dim out_ORG_CODE As String
Dim out_ORG_NAME As String
Dim out_PART_ID As String
Dim out_PART_CODE As String
Dim out_PART_NAME As String
Dim out_MAKE_ID As String
Dim out_make_code As String
Dim out_MAKE_NAME As String
Dim out_REMAIN_QTY As String
Dim out_DATE As String
Dim out_price As String
Dim out_PART_TYPE_ID As String
Dim out_PART_TYPE_CODE As String
Dim out_PART_TYPE_NAME As String
Dim out_UNIT_ID As String
Dim out_UNIT_CODE As String
Dim out_UNIT_SHORT_NAME As String

Dim i As Long
Dim lngQaulity As Long
Dim lngRemainQty As Long

   in_Org_ID = gUser.ORG_ID
   in_BUDGET_TYPE = gCurrBudgetType
   in_PART_CODE = Trim$(txtPart_Code.Text)

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_ID", in_Org_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_ID_SRH", in_Org_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_TYPE", in_BUDGET_TYPE) Then GoTo BEFORE_EXIT
   If Trim$(txtPart_Code.tag) <> "" Then
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "PART_ID", Trim$(txtPart_Code.tag)) Then GoTo BEFORE_EXIT
   End If
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "PART_CODE", in_PART_CODE) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "PART_NAME_LIKE", "N") Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "MAKE_NAME_LIKE", "N") Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "PART_TYPE_NAME_LIKE", "N") Then GoTo BEFORE_EXIT
   mServiceName = "E7_SrhInventory"
   If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   sData = gSaSc.SASDGetValue(rcode, RET_CODE)
   If val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
      Call GetResMsg(ERR_CODE_NO_DATA, "พัสดุภายในคลังสินค้า", sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
   
   lngRemainQty = 0
   If val(sData) <> RET_DATA_NOT_FOUND Then
      nRows = CLng(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))
      nCols = CLng(SASDGetValue(gSaSc, rcode, "COL_COUNT"))
      If nRows > 0 Then
         For i = 0 To nRows - 1
            sData = SASDGetValue_Array(gSaSc, rcode, "RECORD", i)
            icols = 1
            
            out_ORG_ID = GetParam(sData, icols, bEOF)
            out_ORG_CODE = GetParam(sData, icols, bEOF)
            out_ORG_NAME = GetParam(sData, icols, bEOF)
            out_PART_ID = GetParam(sData, icols, bEOF)
            out_PART_CODE = GetParam(sData, icols, bEOF)
            out_PART_NAME = GetParam(sData, icols, bEOF)
            out_MAKE_ID = GetParam(sData, icols, bEOF)
            out_make_code = GetParam(sData, icols, bEOF)
            out_MAKE_NAME = GetParam(sData, icols, bEOF)
            out_REMAIN_QTY = GetParam(sData, icols, bEOF)
            out_DATE = UserDateToThai(GetParam(sData, icols, bEOF), True)
            out_price = Format_Number(GetParam(sData, icols, bEOF), 2, True)
            out_PART_TYPE_ID = GetParam(sData, icols, bEOF)
            out_PART_TYPE_CODE = GetParam(sData, icols, bEOF)
            out_PART_TYPE_NAME = GetParam(sData, icols, bEOF)
            out_UNIT_ID = GetParam(sData, icols, bEOF)
            out_UNIT_CODE = GetParam(sData, icols, bEOF)
            out_UNIT_SHORT_NAME = GetParam(sData, icols, bEOF)
            
            lngRemainQty = lngRemainQty + val(out_REMAIN_QTY)
         Next i
      End If
   End If
   
   lngQaulity = val(UnFormat_Number(txtQuantity.Text))
   If lngQaulity > lngRemainQty Then
      sData = "จำนวนพัสดุเกินยอดคงเหลือ (" & Format_Number(lngRemainQty, 0) & ") ต้องการบันทึกหรือไม่"
      If MsgBox(sData, vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
         mLock.UnlockUI
         If txtQuantity.enabled Then txtQuantity.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   Check_Amount_FromService = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Check_Amount")
   Err.Raise gErrhandler.LastErrNo, "Check_Amount", gErrhandler.LastErrMsg
End Function
