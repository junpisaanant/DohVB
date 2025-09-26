VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS818 
   Appearance      =   0  'Flat
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7050
   ClientLeft      =   -180
   ClientTop       =   2505
   ClientWidth     =   15105
   LinkTopic       =   "Form1"
   ScaleHeight     =   7050
   ScaleWidth      =   15105
   ShowInTaskbar   =   0   'False
   Begin VB.Frame fraButtom 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "Frame4"
      Height          =   510
      Left            =   90
      TabIndex        =   31
      Top             =   6660
      Width           =   11505
      Begin VB.CommandButton cmdPrint 
         Caption         =   "พิมพ์"
         Height          =   375
         Left            =   4400
         TabIndex        =   64
         Top             =   0
         Width           =   1335
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "ลบ"
         Height          =   375
         Left            =   1485
         TabIndex        =   63
         Top             =   0
         Width           =   1335
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   375
         Left            =   2940
         TabIndex        =   13
         Top             =   0
         Width           =   1335
      End
      Begin VB.CommandButton cmdSave 
         Caption         =   "บันทึก"
         Height          =   375
         Left            =   8640
         TabIndex        =   14
         Top             =   0
         Width           =   1335
      End
      Begin VB.CommandButton cmdEdit 
         Caption         =   "แก้ไข"
         Height          =   375
         Left            =   0
         TabIndex        =   12
         Top             =   0
         Width           =   1335
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "ออก"
         Height          =   375
         Left            =   10080
         TabIndex        =   16
         Top             =   0
         Width           =   1335
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ยกเลิก"
         Height          =   375
         Left            =   10080
         TabIndex        =   15
         Top             =   0
         Width           =   1335
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6630
      Left            =   90
      TabIndex        =   18
      Top             =   0
      Width           =   11550
      Begin VB.Frame fra_Top 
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
         Height          =   690
         Left            =   60
         TabIndex        =   39
         Top             =   120
         Width           =   11445
         Begin VB.OptionButton optFlagDaliyYear 
            BackColor       =   &H00FFFFFF&
            Caption         =   "จำหน่าย ประจำปี"
            Enabled         =   0   'False
            Height          =   240
            Left            =   3930
            TabIndex        =   61
            TabStop         =   0   'False
            Top             =   390
            Width           =   1545
         End
         Begin VB.OptionButton optFlagBetweenYear 
            BackColor       =   &H00FFFFFF&
            Caption         =   "จำหน่าย ระหว่างปี"
            Enabled         =   0   'False
            Height          =   240
            Left            =   6090
            TabIndex        =   60
            TabStop         =   0   'False
            Top             =   390
            Width           =   1665
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   345
            Index           =   1
            Left            =   11010
            TabIndex        =   40
            TabStop         =   0   'False
            Top             =   45
            Width           =   375
         End
         Begin EMS.SmartTextBox txtDocNo 
            Height          =   315
            Left            =   8805
            TabIndex        =   0
            Top             =   60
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
            Left            =   5340
            TabIndex        =   17
            Top             =   60
            Width           =   690
            _ExtentX        =   1217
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
         Begin VB.Label lblStatus 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000C0&
            Height          =   195
            Left            =   8460
            TabIndex        =   62
            Top             =   480
            Width           =   2775
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "อ้างถึงเลขที่บันทึก จน.5 "
            ForeColor       =   &H000000FF&
            Height          =   330
            Left            =   6900
            TabIndex        =   42
            Top             =   105
            Width           =   1860
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ประจำปีงบประมาณ "
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   3405
            TabIndex        =   41
            Top             =   105
            Width           =   1860
         End
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "Frame2"
         Height          =   270
         Left            =   3480
         TabIndex        =   53
         Top             =   465
         Width           =   4095
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "รายการ"
         Height          =   4320
         Left            =   120
         TabIndex        =   30
         Top             =   810
         Width           =   11265
         Begin VB.ComboBox cboReason 
            Height          =   315
            ItemData        =   "frmEMSS818.frx":0000
            Left            =   2430
            List            =   "frmEMSS818.frx":0002
            Style           =   2  'Dropdown List
            TabIndex        =   2
            Top             =   3210
            Width           =   1995
         End
         Begin VB.CommandButton CmdDetailSave 
            Caption         =   "แก้ไขรายการ"
            Height          =   345
            Left            =   9960
            TabIndex        =   6
            Top             =   2490
            Width           =   1215
         End
         Begin GridEX20.GridEX grdEX 
            Height          =   2430
            Left            =   90
            TabIndex        =   1
            Top             =   30
            Width           =   11085
            _ExtentX        =   19553
            _ExtentY        =   4286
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
            FormatStyle(1)  =   "frmEMSS818.frx":0004
            FormatStyle(2)  =   "frmEMSS818.frx":0160
            FormatStyle(3)  =   "frmEMSS818.frx":0210
            FormatStyle(4)  =   "frmEMSS818.frx":02C4
            FormatStyle(5)  =   "frmEMSS818.frx":039C
            FormatStyle(6)  =   "frmEMSS818.frx":0454
            ImageCount      =   0
            PrinterProperties=   "frmEMSS818.frx":0534
         End
         Begin EMS.SmartTextBox txtPart_Name 
            Height          =   315
            Left            =   3840
            TabIndex        =   35
            TabStop         =   0   'False
            Top             =   2865
            Width           =   3765
            _ExtentX        =   6641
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
         Begin EMS.SmartTextBox txtCurrentPrice 
            Height          =   315
            Left            =   8430
            TabIndex        =   4
            Top             =   3585
            Width           =   1950
            _ExtentX        =   3440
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
         Begin EMS.SmartTextBox txtOpinion_ReMark 
            Height          =   315
            Left            =   2430
            TabIndex        =   5
            Top             =   3945
            Width           =   5775
            _ExtentX        =   10186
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
            Left            =   8430
            TabIndex        =   43
            TabStop         =   0   'False
            Top             =   2865
            Width           =   1050
            _ExtentX        =   1852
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
         Begin EMS.SmartTextBox txtPrice 
            Height          =   315
            Left            =   8430
            TabIndex        =   46
            TabStop         =   0   'False
            Top             =   3225
            Width           =   1950
            _ExtentX        =   3440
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
         Begin EMS.SmartTextBox txtPart_Code 
            Height          =   315
            Left            =   2430
            TabIndex        =   48
            TabStop         =   0   'False
            Top             =   2865
            Width           =   1365
            _ExtentX        =   2408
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
         Begin EMS.SmartTextBox txtMake_Name 
            Height          =   315
            Left            =   3840
            TabIndex        =   54
            TabStop         =   0   'False
            Top             =   2490
            Width           =   3765
            _ExtentX        =   6641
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
         Begin EMS.SmartTextBox txtMake_Code 
            Height          =   315
            Left            =   2430
            TabIndex        =   55
            TabStop         =   0   'False
            Top             =   2490
            Width           =   1365
            _ExtentX        =   2408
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
         Begin EMS.SmartTextBox txtLast_Sale_Price 
            Height          =   315
            Left            =   2430
            TabIndex        =   3
            Top             =   3585
            Width           =   1950
            _ExtentX        =   3440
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
         Begin EMS.SmartTextBox txtUnitName 
            Height          =   315
            Left            =   9555
            TabIndex        =   71
            TabStop         =   0   'False
            Top             =   2865
            Width           =   825
            _ExtentX        =   1455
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
         Begin VB.Label Label23 
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   4470
            TabIndex        =   59
            Top             =   3705
            Width           =   1815
         End
         Begin VB.Label Label22 
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   10440
            TabIndex        =   58
            Top             =   3615
            Width           =   1815
         End
         Begin VB.Label Label21 
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   10440
            TabIndex        =   57
            Top             =   3270
            Width           =   1815
         End
         Begin VB.Label Label20 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ยี่ห้อ"
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   495
            TabIndex        =   56
            Top             =   2535
            Width           =   1860
         End
         Begin VB.Label Label18 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ความเห็นคณะกรรมการฯ"
            ForeColor       =   &H00C00000&
            Height          =   330
            Left            =   570
            TabIndex        =   49
            Top             =   3240
            Width           =   1815
         End
         Begin VB.Label Label17 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ราคาซื้อหรือได้มา "
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   6840
            TabIndex        =   47
            Top             =   3270
            Width           =   1590
         End
         Begin VB.Label Label16 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "รวมราคาขายทอดตลาดครั้งสุดท้าย "
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   0
            TabIndex        =   45
            Top             =   3630
            Width           =   2355
         End
         Begin VB.Label Label15 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวน "
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   6540
            TabIndex        =   44
            Top             =   2910
            Width           =   1815
         End
         Begin VB.Label Label14 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ความเห็น "
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   -270
            TabIndex        =   38
            Top             =   3975
            Width           =   2625
         End
         Begin VB.Label Label13 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ราคาที่เหลือในปัจจุบัน "
            ForeColor       =   &H00C00000&
            Height          =   330
            Left            =   6615
            TabIndex        =   37
            Top             =   3630
            Width           =   1815
         End
         Begin VB.Label Label12 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "พัสดุ "
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   525
            TabIndex        =   36
            Top             =   2910
            Width           =   1860
         End
         Begin VB.Shape Shape1 
            BackColor       =   &H00000000&
            BackStyle       =   1  'Opaque
            BorderColor     =   &H00000000&
            FillColor       =   &H00F6CB8E&
            FillStyle       =   0  'Solid
            Height          =   4305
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
         TabIndex        =   21
         Top             =   6210
         Width           =   11310
         Begin EMS.SmartTextBox txtUsrCreatedate 
            Height          =   315
            Left            =   3960
            TabIndex        =   22
            Top             =   30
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
            Text            =   "31/12/2546"
            Id              =   ""
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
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
            TabIndex        =   23
            Top             =   30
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
            Text            =   "31/12/2546"
            Id              =   ""
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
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
            TabIndex        =   24
            Top             =   30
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
            Text            =   "User ID."
            Id              =   ""
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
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
            TabIndex        =   25
            Top             =   30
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
            Text            =   "User ID."
            Id              =   ""
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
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
            TabIndex        =   29
            Top             =   75
            Width           =   1140
         End
         Begin VB.Label Label9 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง "
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   0
            TabIndex        =   28
            Top             =   75
            Width           =   1050
         End
         Begin VB.Label Label10 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้แก้ไข "
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   5625
            TabIndex        =   27
            Top             =   75
            Width           =   1050
         End
         Begin VB.Label Label11 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่แก้ไข "
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   8280
            TabIndex        =   26
            Top             =   75
            Width           =   1365
         End
      End
      Begin VB.CommandButton cmdCalen 
         Height          =   315
         Index           =   1
         Left            =   11025
         Picture         =   "frmEMSS818.frx":070C
         Style           =   1  'Graphical
         TabIndex        =   20
         TabStop         =   0   'False
         Top             =   5145
         Width           =   375
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   285
         Index           =   1
         Left            =   9780
         TabIndex        =   8
         Top             =   5160
         Width           =   1185
         _ExtentX        =   2090
         _ExtentY        =   503
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   285
         Index           =   0
         Left            =   3240
         TabIndex        =   7
         Top             =   5160
         Width           =   1185
         _ExtentX        =   2090
         _ExtentY        =   503
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.CommandButton cmdCalen 
         Height          =   315
         Index           =   0
         Left            =   4425
         Picture         =   "frmEMSS818.frx":0E0C
         Style           =   1  'Graphical
         TabIndex        =   50
         TabStop         =   0   'False
         Top             =   5145
         Width           =   375
      End
      Begin EMS.SmartTextBox txtPosition1 
         Height          =   315
         Left            =   1950
         TabIndex        =   9
         Top             =   5850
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
         TabIndex        =   10
         Top             =   5850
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
         TabIndex        =   11
         Top             =   5850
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
         TabIndex        =   68
         Top             =   5490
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
         TabIndex        =   69
         Top             =   5490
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
         Left            =   1950
         TabIndex        =   70
         Top             =   5490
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
      Begin VB.Label Label26 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่ง "
         ForeColor       =   &H00C00000&
         Height          =   330
         Left            =   7860
         TabIndex        =   67
         Top             =   5910
         Width           =   1050
      End
      Begin VB.Label Label25 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่ง "
         ForeColor       =   &H00C00000&
         Height          =   330
         Left            =   4410
         TabIndex        =   66
         Top             =   5880
         Width           =   1050
      End
      Begin VB.Label Label24 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ตำแหน่ง "
         ForeColor       =   &H00C00000&
         Height          =   330
         Left            =   870
         TabIndex        =   65
         Top             =   5880
         Width           =   1050
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "สอบหาข้อเท็จจริง "
         ForeColor       =   &H00C00000&
         Height          =   330
         Left            =   525
         TabIndex        =   52
         Top             =   5580
         Width           =   1410
      End
      Begin VB.Label Label19 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่แต่งตั้งคณะกรรมการสอบหาข้อเท็จจริง "
         ForeColor       =   &H00C00000&
         Height          =   210
         Left            =   210
         TabIndex        =   51
         Top             =   5175
         Width           =   2940
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "กรรมการ "
         ForeColor       =   &H00C00000&
         Height          =   330
         Left            =   7065
         TabIndex        =   34
         Top             =   5535
         Width           =   1860
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "กรรมการ "
         ForeColor       =   &H00C00000&
         Height          =   330
         Left            =   4410
         TabIndex        =   33
         Top             =   5535
         Width           =   1050
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ประธานคณะกรรมการ"
         ForeColor       =   &H00C00000&
         Height          =   330
         Left            =   15
         TabIndex        =   32
         Top             =   5400
         Width           =   1860
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่จัดทำ  "
         ForeColor       =   &H00C00000&
         Height          =   210
         Left            =   8790
         TabIndex        =   19
         Top             =   5205
         Width           =   1020
      End
      Begin VB.Shape Shape2 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   1  'Opaque
         BorderStyle     =   0  'Transparent
         Height          =   4995
         Left            =   45
         Top             =   1215
         Width           =   11445
      End
   End
End
Attribute VB_Name = "frmEMSS818"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS818"
Private Const SCREEN_ID = "EMSS818"
Private Const TITLE_NAME = "การตรวจสอบวัสดุเครื่องจักรกล เพื่อจำหน่าย (จน.6)"

Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Private Const CONST_COL_COUNT = 16
Private Const CONST_NO = 0  ' ลำดับ
Private Const CONST_MAKE_CODE = 1 '  ยี่ห้อ
Private Const CONST_MAKE_NAME = 2 '  ชื่อยี่ห้อ
Private Const CONST_PART_CODE = 3 '  หมายเลขพัสดุ
Private Const CONST_PART_NAME = 4 '  ชื่อพัสดุ
Private Const CONST_QUANTITY = 5 'จำนวน
Private Const CONST_UNIT_NAME = 6
Private Const CONST_PRICE = 7 'ราคาซื้อ
Private Const CONST_CURRENT_PRICE = 8 'ราคาปัจจุบัน
Private Const CONST_LAST_SALES_PRICE = 9 'ราคาขายทอดตลาดครั้งสุดท้าย
Private Const CONST_FLAG_DISPOSAL_NAME = 10 'FLAG ควรจำหน่ายY : ควรจำหน่ายN : ควรระงับ
Private Const CONST_OPINION_REMARK = 11 'หมายเหตุ
Private Const CONST_JN5_D_ID = 12 'ID ของรายละเอียด จน.1
Private Const CONST_PART_ID = 13 'ID พัสดุอื่นๆ
Private Const CONST_FLAG_DISPOSAL = 14 'FLAG ควรจำหน่ายY : ควรจำหน่ายN : ควรระงับ
Private Const CONST_FLAG_APPROVE = 15 'FLAG อนุมัติ


Private Type TypeMode
   Mode As Enum_ScrMode
End Type
Private mScreenMasterMode As TypeMode
Private mEDocNo As String
Private mOBJECT_CODE As String
Private mJN5_DocDate As String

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

Public Property Let gOBJECT_CODE(pData As String)
      mOBJECT_CODE = pData
End Property

Private Sub cboReason_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If cboReason.listindex = 2 Then
      txtLast_Sale_Price.Text = ""
      txtCurrentPrice.Text = ""
      txtOpinion_ReMark.Text = ""
      txtLast_Sale_Price.TabStop = False
      txtLast_Sale_Price.Locked = True
      txtCurrentPrice.TabStop = False
      txtCurrentPrice.Locked = True
      txtOpinion_ReMark.TabStop = False
      txtOpinion_ReMark.Locked = True
      txtCurrentPrice.BackColor = &HE0E0E0
      txtLast_Sale_Price.BackColor = &HE0E0E0
      txtOpinion_ReMark.BackColor = &HE0E0E0
   ElseIf cboReason.listindex = 0 Or cboReason.listindex = 1 Then
      txtLast_Sale_Price.TabStop = True
      txtLast_Sale_Price.Locked = False
      txtCurrentPrice.TabStop = True
      txtCurrentPrice.Locked = False
      txtOpinion_ReMark.TabStop = True
      txtOpinion_ReMark.Locked = False
      txtLast_Sale_Price.BackColor = vbWhite
      txtCurrentPrice.BackColor = vbWhite
      txtOpinion_ReMark.BackColor = vbWhite
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboReason_Click")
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

   Call ClickCalendar(MskDate(Index))
   mLock.UnlockUI
   If MskDate(Index).enabled Then MskDate(Index).SetFocus
   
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
   Dim Errcode As Long
   If mScreenMasterMode.Mode = edit Then blnEdit = True Else blnEdit = False
   mScreenMasterMode.Mode = Initial
   Call bSetUI(Initial)
   Call mCArray.Clear
   Call mCGridEx.Rebind
   If blnEdit Then
      txtDocNo.Text = mEDocNo
      If Not LoadData(Errcode, "E", mEDocNo) Then GoTo BEFORE_EXIT
      Call Chk_Enable_Master(Errcode)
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

Dim sDocNo As String
Dim Errcode As Long

If MskDate(1).Text = gConstMskDate Then
   Call GetResMsg(0, "ไม่สามารถลบได้ เนื่องจาก อ้างถึงเลขที่บันทึก จน.5 ยังไม่ได้ทำ จน.6", , vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

If MsgBox(GetMsg(Delete_Data_Confirm, TITLE_NAME), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
sDocNo = Trim$(txtDocNo.Text)
If Not Delete_ToDB Then GoTo BEFORE_EXIT
mScreenMasterMode.Mode = Initial
Call bSetUI(mScreenMasterMode.Mode)
Call mCArray.Clear
Call mCGridEx.Rebind
txtDocNo.Text = ""
mLock.UnlockUI
If txtDocNo.enabled Then txtDocNo.SetFocus

'SPLERK MOD ไม่ต้อง Load ใหม่ ให้ดูเหมือน ลบ จน.6 ทั้งใบ
'mScreenMasterMode.Mode = Initial
'Call bSetUI(mScreenMasterMode.Mode)
'Call mCArray.Clear
'Call mCGridEx.Rebind
'txtDocNo.Text = sDocNo
'If Not LoadData(Errcode, "E", sDocNo) Then GoTo BEFORE_EXIT
'Call Chk_Enable_Master(Errcode)
'Call FillData
'mLock.UnlockUI
'If txtDocNo.Enabled Then txtDocNo.SetFocus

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
Dim sData As String, sDataThai As String
Dim sJN5_ID As String, sDOC_NO As String
Dim sORG_ID As String

Dim mServiceName As String
Delete_ToDB = False

sJN5_ID = Trim$(txtDocNo.tag)
sDOC_NO = Trim$(txtDocNo.Text)
sORG_ID = gUser.Org_ID

pSASD = gSaSc.SASDAlloc
If Not modUtil.SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "JN5_ID", sJN5_ID) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "DOC_NO", sDOC_NO) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_ID", sORG_ID) Then GoTo BEFORE_EXIT
mServiceName = "E8_DelJN6"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
If rcode <= 0 Then
   Call GetResMsg(0, GetMsg(Delete_Data_Fail), mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, "RET_CODE")

If val(sData) = RET_INVALID_PRECONDITION Then
      sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
      sDataThai = gSaSc.SASDGetValue(rcode, RET_MSG_TH)
      Call GetResMsg(0, GetMsg(Delete_Data_Fail, vbNewLine & sDataThai), sData, vbInformation, MSG_TITLE_INFORMATION)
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

Private Sub CmdDetailSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
If Not Validate_Detail(False) Then GoTo BEFORE_EXIT
Call Add_Data_To_Grid(False)
mLock.UnlockUI
If grdEX.enabled Then grdEX.SetFocus


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "CmdDetailSave_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Add_Data_To_Grid(ByVal blnAdd As Boolean)
On Error GoTo ErrHandle
Dim iRow As Long
Dim pData(CONST_COL_COUNT - 1) As String

pData(CONST_CURRENT_PRICE) = Format_Number(Trim$(txtCurrentPrice.Text), 2, True)
pData(CONST_LAST_SALES_PRICE) = Format_Number(Trim$(txtLast_Sale_Price.Text), 2, True)
pData(CONST_OPINION_REMARK) = Trim$(txtOpinion_ReMark.Text)

If cboReason.listindex = 0 Then
   pData(CONST_FLAG_DISPOSAL) = FLAG_Y
   pData(CONST_FLAG_DISPOSAL_NAME) = gConstFLAG_OFFICER_DISPOSAL_Y
ElseIf cboReason.listindex = 1 Then
   pData(CONST_FLAG_DISPOSAL) = FLAG_N
   pData(CONST_FLAG_DISPOSAL_NAME) = gConstFLAG_OFFICER_DISPOSAL_N
Else
   pData(CONST_FLAG_DISPOSAL) = ""
   pData(CONST_FLAG_DISPOSAL_NAME) = ""
   pData(CONST_CURRENT_PRICE) = ""
   pData(CONST_LAST_SALES_PRICE) = ""
   pData(CONST_OPINION_REMARK) = ""
End If

If blnAdd Then
   '...................
Else
   iRow = grdEX.Row
   mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_CURRENT_PRICE) = pData(CONST_CURRENT_PRICE)
   mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_LAST_SALES_PRICE) = pData(CONST_LAST_SALES_PRICE)
   mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_OPINION_REMARK) = pData(CONST_OPINION_REMARK)
   mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_FLAG_DISPOSAL) = pData(CONST_FLAG_DISPOSAL)
   mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_FLAG_DISPOSAL_NAME) = pData(CONST_FLAG_DISPOSAL_NAME)
   mCGridEx.Rebind
   grdEX.Row = iRow
End If


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Add_Data_To_Grid")
   Err.Raise gErrhandler.LastErrNo, "Add_Data_To_Grid", gErrhandler.LastErrMsg
End Sub

Private Sub Chk_Enable_Cmd_Detail()
On Error GoTo ErrHandle

If grdEX.ItemCount > 0 Then
   CmdDetailSave.enabled = True
Else
   CmdDetailSave.enabled = False
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Chk_Enable_Cmd_Detail")
   Err.Raise gErrhandler.LastErrNo, "Chk_Enable_Cmd_Detail", gErrhandler.LastErrMsg
End Sub

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   mScreenMasterMode.Mode = edit
   Call bSetUI(mScreenMasterMode.Mode)
   Call Chk_Enable_Cmd_Detail
   Call FillData
   mEDocNo = Trim$(txtDocNo.Text)
   mLock.UnlockUI
   If grdEX.enabled Then grdEX.SetFocus
   MskDate(0).enabled = False
   cmdCalen(0).enabled = False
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
   Err.Raise gErrhandler.LastErrNo, "cmdExit_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdFind_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Index = 1 Then
      'frmEMSS832.Show 1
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

Private Sub ShowPopUpDocNo()
On Error GoTo ErrHandle

Dim sJN_ID As String, sDoc_Date As String
Dim sDOC_NO As String
Dim sUsrCreate As String, sUsrCreateDate As String
Dim sUsrUpdate As String, sUsrUpdateDate As String
Dim Errcode As Long
Dim FrmPopUp As frmEMSS830

Set FrmPopUp = New frmEMSS830
    FrmPopUp.gORG_ID = gUser.Org_ID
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
   mScreenMasterMode.Mode = Initial
   Call bSetUI(mScreenMasterMode.Mode)
   txtDocNo.Text = sDOC_NO
   If Not LoadData(Errcode, "S", sJN_ID) Then GoTo BEFORE_EXIT
   Call Chk_Enable_Master(Errcode)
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
   Call Caption_Approve(grdEX.RowIndex(grdEX.Row))
   txtMake_Code.Text = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_MAKE_CODE))
   txtMake_Name.Text = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_MAKE_NAME))
   txtPart_Code.tag = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_PART_ID))
   txtPart_Code.Text = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_PART_CODE))
   txtPart_Name.Text = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_PART_NAME))
   txtQuantity.Text = Format_Number(Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_QUANTITY)), 0, True)
   txtUnitName.Text = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_UNIT_NAME))
   txtPrice.Text = Format_Number(Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_PRICE)), 2, True)
   txtCurrentPrice.Text = Format_Number(Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_CURRENT_PRICE)), 2, True)
   txtLast_Sale_Price.Text = Format_Number(Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_LAST_SALES_PRICE)), 2, True)
   txtOpinion_ReMark.Text = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_OPINION_REMARK))
   
   If Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_FLAG_DISPOSAL)) = FLAG_Y Then
      cboReason.listindex = 0
   ElseIf Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_FLAG_DISPOSAL)) = FLAG_N Then
      cboReason.listindex = 1
   Else
      cboReason.listindex = 2
      txtCurrentPrice.Text = ""
      txtLast_Sale_Price.Text = ""
      txtOpinion_ReMark.Text = ""
   End If
   If mScreenMasterMode.Mode <> Initial Then
      If Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_FLAG_APPROVE)) = FLAG_Y Then
         Call Lock_ForEdit(False) ' can't Edit
      Else
         Call Lock_ForEdit(True)  ' can Edit
         If Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_FLAG_DISPOSAL)) = FLAG_Y Then
            mLock.UnlockUI
            cboReason.listindex = 0
            cboReason_Click
            mLock.LockUI
         ElseIf Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_FLAG_DISPOSAL)) = FLAG_N Then
            mLock.UnlockUI
            cboReason.listindex = 1
            cboReason_Click
            mLock.LockUI
         Else
            mLock.UnlockUI
            cboReason.listindex = 2
            cboReason_Click
            mLock.LockUI
         End If
      End If
   Else
      Call Lock_ForEdit(False) ' can't Edit
   End If
Else

     Call ClearData_Detail
     Call Lock_ForEdit(False) ' can't Edit
     Call Caption_Approve(0)
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData")
   Err.Raise gErrhandler.LastErrNo, "FillData", gErrhandler.LastErrMsg
End Sub

Private Function LoadData(ByRef Errcode As Long, ByVal sServiceOption As String, sCode As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim pData() As String
Dim sFlag As String, sMskDate As String
Dim sUsrCreate As String, sUsrCreateDate As String
Dim sUsrUpdate As String, sUsrUpdateDate As String
Dim mServiceName As String, sLastSalePrice As String
Dim mTemp As String
Dim i As Long
LoadData = False
mCArray.Clear
mCGridEx.DataClear

pSASD = gSaSc.SASDAlloc
If Not modUtil.SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", sServiceOption) Then GoTo BEFORE_EXIT

If sServiceOption = "S" Then
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "JN5_ID", sCode) Then GoTo BEFORE_EXIT
Else
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "DOC_NO", sCode) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
End If
mServiceName = "E8_GetJN6"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
sData = gSaSc.SASDGetValue(rcode, RET_CODE)
If val(sData) = RET_DATA_NOT_FOUND Then
   mCGridEx.Rebind
   LoadData = True
   Errcode = ERR_CODE_NO_DATA
   Call GetResMsg(0, GetMsg(No_Data_Found, "อ้างถึงเลขที่บันทึก จน.5"), , vbInformation, MSG_TITLE_INFORMATION)
   lblStatus.Caption = ""
   txtDocNo.Text = ""
   cboReason.listindex = -1
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   If val(sData) = RET_ERROR_CUSTOM Then
      sData = gSaSc.SASDGetValue(rcode, "RET_MSG_TH")
      Call GetResMsg(ERR_CODE_NO_DATA, sData, , vbCritical, MSG_TITLE_CRITICAL)
      lblStatus.Caption = ""
      txtDocNo.Text = ""
      cboReason.listindex = -1
      GoTo BEFORE_EXIT
   End If
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   lblStatus.Caption = ""
   GoTo BEFORE_EXIT
End If

txtDocNo.tag = SASDGetValue(gSaSc, rcode, "JN5_ID")
txtYear.Text = SASDGetValue(gSaSc, rcode, "BUDGET_YEAR")
cboCommitee1.Text = SASDGetValue(gSaSc, rcode, "JN6_COMMITTEE_NAME1")
cboCommitee2.Text = SASDGetValue(gSaSc, rcode, "JN6_COMMITTEE_NAME2")
cboCommitee3.Text = SASDGetValue(gSaSc, rcode, "JN6_COMMITTEE_NAME3")
txtPosition1.Text = SASDGetValue(gSaSc, rcode, "JN6_POSITION1")
txtPosition2.Text = SASDGetValue(gSaSc, rcode, "JN6_POSITION2")
txtPosition3.Text = SASDGetValue(gSaSc, rcode, "JN6_POSITION3")
sUsrCreate = SASDGetValue(gSaSc, rcode, "JN6_CREATE_USER")
sUsrCreateDate = SASDGetValue(gSaSc, rcode, "JN6_CREATE_DATETIME")
sUsrUpdate = SASDGetValue(gSaSc, rcode, "JN6_UPDATE_USER")
sUsrUpdateDate = SASDGetValue(gSaSc, rcode, "JN6_UPDATE_DATETIME")
txtUsrCreate.Text = sUsrCreate
txtUsrCreateDate.Text = ThaiDate(sUsrCreateDate)
txtUsrUpdate.Text = sUsrUpdate
txtUsrUpdateDate.Text = ThaiDate(sUsrUpdateDate)

mJN5_DocDate = SASDGetValue(gSaSc, rcode, "JN5_DOC_DATE")
If mJN5_DocDate <> "" Then
   mJN5_DocDate = ThaiDate(mJN5_DocDate)
End If

sMskDate = SASDGetValue(gSaSc, rcode, "JN6_ESTABLISH_DATE")
If Trim$(sMskDate) <> "" Then
   MskDate(0).Text = ThaiDate(sMskDate, True)
Else
   MskDate(0).Text = gConstMskDate
End If

sMskDate = SASDGetValue(gSaSc, rcode, "JN6_DOC_DATE")
If Trim$(sMskDate) <> "" Then
   MskDate(1).Text = ThaiDate(sMskDate, True)
Else
   MskDate(1).Text = gConstMskDate
End If

sFlag = SASDGetValue(gSaSc, rcode, "FLAG_YEARLY")
If sFlag = FLAG_Y Then
   mLock.UnlockUI
   optFlagDaliyYear.value = True
   mLock.LockUI
Else
   mLock.UnlockUI
   optFlagBetweenYear.value = True
   mLock.LockUI
End If

sData = gSaSc.SASDGetValue(rcode, ROW_COUNT)
Rowcount = val(sData)
ReDim pData(CONST_COL_COUNT - 1) As String

For i = 0 To Rowcount - 1

   pData(CONST_NO) = i + 1
   pData(CONST_MAKE_CODE) = SASDGetValue_Array(gSaSc, rcode, "MAKE_CODE", i)
   pData(CONST_MAKE_NAME) = SASDGetValue_Array(gSaSc, rcode, "MAKE_NAME", i)
   pData(CONST_PART_CODE) = SASDGetValue_Array(gSaSc, rcode, "PART_CODE", i)
   pData(CONST_PART_NAME) = SASDGetValue_Array(gSaSc, rcode, "PART_NAME", i)
   pData(CONST_QUANTITY) = SASDGetValue_Array(gSaSc, rcode, "QUANTITY", i)
   pData(CONST_UNIT_NAME) = SASDGetValue_Array(gSaSc, rcode, "UNIT_NAME", i)
   pData(CONST_PRICE) = Format_Number(SASDGetValue_Array(gSaSc, rcode, "PRICE", i), 2, True)
   pData(CONST_CURRENT_PRICE) = Format_Number(SASDGetValue_Array(gSaSc, rcode, "CURRENT_PRICE", i), 2, True)
   pData(CONST_LAST_SALES_PRICE) = SASDGetValue_Array(gSaSc, rcode, "LAST_SALES_PRICE", i)
   pData(CONST_OPINION_REMARK) = SASDGetValue_Array(gSaSc, rcode, "OPINION_REMARK", i)
   pData(CONST_JN5_D_ID) = SASDGetValue_Array(gSaSc, rcode, "JN5_D_ID", i)
   pData(CONST_PART_ID) = SASDGetValue_Array(gSaSc, rcode, "PART_ID", i)
   pData(CONST_FLAG_DISPOSAL) = SASDGetValue_Array(gSaSc, rcode, "FLAG_DISPOSAL", i)
   pData(CONST_FLAG_APPROVE) = SASDGetValue_Array(gSaSc, rcode, "FLAG_APPROVE", i)
   
   
   If Trim$(pData(CONST_FLAG_DISPOSAL)) = FLAG_Y Then
      pData(CONST_FLAG_DISPOSAL_NAME) = gConstFLAG_OFFICER_DISPOSAL_Y
   ElseIf Trim$(pData(CONST_FLAG_DISPOSAL)) = FLAG_N Then
      pData(CONST_FLAG_DISPOSAL_NAME) = gConstFLAG_OFFICER_DISPOSAL_N
   Else
      pData(CONST_FLAG_DISPOSAL_NAME) = ""
   End If
   
   If val(pData(CONST_LAST_SALES_PRICE)) = 0 Then
     pData(CONST_QUANTITY) = val(pData(CONST_QUANTITY))
     If Not GetLastSalePrice(Trim$(pData(CONST_PART_ID)), Trim$(pData(CONST_QUANTITY)), sLastSalePrice) Then
        mCArray.Clear
        mCGridEx.Rebind
        Call CallSASDFree(gSaSc, pSASD, rcode)
        GoTo BEFORE_EXIT
     End If
     pData(CONST_QUANTITY) = Format_Number(pData(CONST_QUANTITY), 0, True)
     pData(CONST_LAST_SALES_PRICE) = Format_Number(sLastSalePrice, 2, True)
     
   Else
      pData(CONST_QUANTITY) = Format_Number(pData(CONST_QUANTITY), 0, True)
      pData(CONST_LAST_SALES_PRICE) = Format_Number(pData(CONST_LAST_SALES_PRICE), 2, True)
   End If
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

Private Sub Caption_Approve(ByVal iRow As Long)
On Error GoTo ErrHandle

If mCArray.ItemCount > 0 Then
   If Trim$(mCArray.data(iRow, CONST_FLAG_APPROVE)) = FLAG_Y Then
      lblStatus.Caption = "****** อนุมัติแล้ว ******"
   Else
      lblStatus.Caption = ""
   End If
Else
   lblStatus.Caption = ""
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Caption_Approve")
   Err.Raise gErrhandler.LastErrNo, "Caption_Approve", gErrhandler.LastErrMsg
End Sub

Private Function GetLastSalePrice(ByVal sPART_ID As String, ByVal sQuantity As String, ByRef sLAST_SALE_PRICE As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pData(0) As String
Dim sMsgThai As String
Dim mServiceName  As String
GetLastSalePrice = False

pSASD = gSaSc.SASDAlloc
If Not modUtil.SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "PART_ID", sPART_ID) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "QUANTITY", sQuantity) Then GoTo BEFORE_EXIT
mServiceName = "E8_GetLastSalePrice"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
If rcode <= 0 Then
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
   sLAST_SALE_PRICE = "0"
   GetLastSalePrice = True
   GoTo BEFORE_EXIT
   '..................
ElseIf val(sData) = RET_INVALID_PRECONDITION Or val(sData) = RET_DUPLICATE_DATA Then
   sMsgThai = gSaSc.SASDGetValue(rcode, RET_MSG_TH)
   Call GetResMsg(0, GetMsg(Invalid_Data, , " " & sMsgThai), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

pData(0) = SASDGetValue(gSaSc, rcode, "LAST_SALE_PRICE")
sLAST_SALE_PRICE = pData(0)

GetLastSalePrice = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetLastSalePrice")
   Err.Raise gErrhandler.LastErrNo, "GetLastSalePrice", gErrhandler.LastErrMsg
End Function


Private Function Update_ToDB() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String, sDetailThai As String

Dim i As Long, lngRowCount As Long
Dim mServiceName As String
Update_ToDB = False

Dim in_Org_ID As String
Dim in_JN5_ID As String
Dim in_JN6_DOC_DATE As String
Dim in_JN6_ESTABLISH_DATE As String
Dim in_JN6_COMMITTEE_NAME1 As String
Dim in_JN6_COMMITTEE_NAME2 As String
Dim in_JN6_COMMITTEE_NAME3 As String
Dim in_JN5_D_ID As String
Dim in_PART_ID As String
Dim in_CURRENT_PRICE As String
Dim in_LAST_SALES_PRICE As String
Dim in_FLAG_DISPOSAL As String
Dim in_OPINION_REMARK As String
Dim in_DOC_NO As String
Dim in_JN6_POSITION1 As String
Dim in_JN6_POSITION2 As String
Dim in_JN6_POSITION3 As String

in_JN5_ID = Trim$(txtDocNo.tag)
in_Org_ID = gUser.Org_ID
in_JN6_DOC_DATE = DateDMY2YMD(Trim$(MskDate(1).Text))
in_JN6_ESTABLISH_DATE = DateDMY2YMD(Trim$(MskDate(0).Text))
in_JN6_COMMITTEE_NAME1 = Trim$(cboCommitee1.Text)
in_JN6_COMMITTEE_NAME2 = Trim$(cboCommitee2.Text)
in_JN6_COMMITTEE_NAME3 = Trim$(cboCommitee3.Text)
in_DOC_NO = Trim$(txtDocNo.Text)
in_JN6_POSITION1 = Trim$(txtPosition1.Text)
in_JN6_POSITION2 = Trim$(txtPosition2.Text)
in_JN6_POSITION3 = Trim$(txtPosition3.Text)

pSASD = gSaSc.SASDAlloc
If Not modUtil.SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_ID", in_Org_ID) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "DOC_NO", in_DOC_NO) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "JN5_ID", in_JN5_ID) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "JN6_DOC_DATE", in_JN6_DOC_DATE) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "JN6_ESTABLISH_DATE", in_JN6_ESTABLISH_DATE) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "JN6_COMMITTEE_NAME1", in_JN6_COMMITTEE_NAME1) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "JN6_COMMITTEE_NAME2", in_JN6_COMMITTEE_NAME2) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "JN6_COMMITTEE_NAME3", in_JN6_COMMITTEE_NAME3) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "JN6_POSITION1", in_JN6_POSITION1) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "JN6_POSITION2", in_JN6_POSITION2) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "JN6_POSITION3", in_JN6_POSITION3) Then GoTo BEFORE_EXIT

lngRowCount = 0
For i = 1 To mCArray.ItemCount

   in_JN5_D_ID = Trim$(mCArray.data(i, CONST_JN5_D_ID))
   in_PART_ID = Trim$(mCArray.data(i, CONST_PART_ID))
   in_CURRENT_PRICE = Format_Number(Trim$(mCArray.data(i, CONST_CURRENT_PRICE)), 2, False)
   in_LAST_SALES_PRICE = Format_Number(Trim$(mCArray.data(i, CONST_LAST_SALES_PRICE)), 2, False)
   If Trim$(mCArray.data(i, CONST_FLAG_DISPOSAL)) = FLAG_Y Then
      in_FLAG_DISPOSAL = FLAG_Y
   ElseIf Trim$(mCArray.data(i, CONST_FLAG_DISPOSAL)) = FLAG_N Then
      in_FLAG_DISPOSAL = FLAG_N
   Else
      in_FLAG_DISPOSAL = ""
   End If
   
   in_OPINION_REMARK = Trim$(mCArray.data(i, CONST_OPINION_REMARK))
   If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "JN5_D_ID", in_JN5_D_ID, lngRowCount) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "PART_ID", in_PART_ID, lngRowCount) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "CURRENT_PRICE", in_CURRENT_PRICE, lngRowCount) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "LAST_SALES_PRICE", in_LAST_SALES_PRICE, lngRowCount) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "FLAG_DISPOSAL", in_FLAG_DISPOSAL, lngRowCount) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "OPINION_REMARK", in_OPINION_REMARK, lngRowCount) Then GoTo BEFORE_EXIT
   lngRowCount = lngRowCount + 1
Next
If Not modUtil.SASDAddVar(gSaSc, pSASD, "ROW_COUNT", CStr(lngRowCount)) Then GoTo BEFORE_EXIT
mServiceName = "E8_ConfJN6"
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

Private Function Validate_Detail(ByVal blncmdAdd As Boolean) As Boolean
On Error GoTo ErrHandle
Validate_Detail = False

If cboReason.Text = "" Or cboReason.listindex = 2 Then
   Call GetResMsg(0, "กรุณาเลือกความเห็นคณะกรรมการฯ", , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   If cboReason.enabled Then cboReason.SetFocus
   GoTo BEFORE_EXIT
End If

If cboReason.listindex <> 2 Then

'   If Trim$(txtLast_Sale_Price.Text) = "" Then
'      Call GetResMsg(0, GetMsg(Missing_Data, "ราคาขายทอดตลาดครั้งสุดท้าย"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      If txtLast_Sale_Price.enabled Then txtLast_Sale_Price.SetFocus
'      GoTo BEFORE_EXIT
'   Else
    If Trim$(txtLast_Sale_Price.Text) <> "" Then
      If Not CheckNumberFloating(UnFormat_Number(txtLast_Sale_Price.Text), gConstFormat_16Digit) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "ราคาขายทอดตลาดครั้งสุดท้าย", " [ตัวเลขทศนิยม 14,2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtLast_Sale_Price.enabled Then txtLast_Sale_Price.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
'   End If
   
   
   If Trim$(txtCurrentPrice.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ราคาที่เหลือในปัจจุบัน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtCurrentPrice.enabled Then txtCurrentPrice.SetFocus
      GoTo BEFORE_EXIT
   Else
      If Not CheckNumberFloating(txtCurrentPrice.Text, gConstFormat_16Digit) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "ราคาที่เหลือในปัจจุบัน", " [ตัวเลขทศนิยม 14,2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtCurrentPrice.enabled Then txtCurrentPrice.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
      
End If


Validate_Detail = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Detail")
   Err.Raise gErrhandler.LastErrNo, "Validate_Detail", gErrhandler.LastErrMsg
End Function


Private Function Validate_Master() As Boolean
On Error GoTo ErrHandle
Dim cls As clsValidateCboOfficer
Dim sTempDate1 As String
Dim sTempDate2 As String
Set cls = New clsValidateCboOfficer
Validate_Master = False

If Not CheckDataInGrid Then
   mLock.UnlockUI
   If grdEX.enabled Then grdEX.SetFocus
   GoTo BEFORE_EXIT
End If

If MskDate(0).Text = gConstMskDate Then
   Call GetResMsg(0, GetMsg(Missing_Data, "วันที่แต่งตั้งคณะกรรมการสอบหาข้อเท็จจริง"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   MskDate(0).SetFocus
   GoTo BEFORE_EXIT
Else
   If Not Validate_Date(MskDate(0).Text, True, , "วันที่แต่งตั้งคณะกรรมการสอบหาข้อเท็จจริง", , False) Then
      mLock.UnlockUI
      MskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
End If

If MskDate(1).Text = gConstMskDate Then
   Call GetResMsg(0, GetMsg(Missing_Data, "วันที่จัดทำ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   MskDate(1).SetFocus
   GoTo BEFORE_EXIT
Else
   If Not Validate_Date(MskDate(1).Text, True, , "วันที่จัดทำ", , False) Then
      mLock.UnlockUI
      MskDate(1).SetFocus
      GoTo BEFORE_EXIT
   End If
End If

  
If Trim$(cboCommitee1.Text) = "" Then
   Call GetResMsg(0, GetMsg(Missing_Data, "ประธานคณะกรรมการ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   cboCommitee1.SetFocus
   GoTo BEFORE_EXIT
End If

If Trim$(txtPosition1.Text) = "" Then
   Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่งประธานคณะกรรมการ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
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

If Trim$(cboCommitee2.Text) = Trim$(cboCommitee3.Text) Then
   Call GetResMsg(0, "ข้อมูลไม่ถูกต้องชื่อกรรมการซ้ำ", , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   cboCommitee3.SetFocus
   GoTo BEFORE_EXIT
End If

If Trim$(txtPosition3.Text) = "" Then
   Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่งกรรมการ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   txtPosition3.SetFocus
   GoTo BEFORE_EXIT
End If

   If mJN5_DocDate <> "" Then
      sTempDate1 = DateDMY2YMD(MskDate(1).Text)
      sTempDate1 = Replace(sTempDate1, "-", "")

      sTempDate2 = DateDMY2YMD(mJN5_DocDate)
      sTempDate2 = Replace(sTempDate2, "-", "")

      If val(sTempDate2) > val(sTempDate1) Then
         Call GetResMsg(0, "วันที่จัดทำ จน.6 ต้องไม่น้อยกว่าวันที่จัดทำ จน.5 (" & mJN5_DocDate & ")", , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If MskDate(1).enabled Then MskDate(1).SetFocus
         GoTo BEFORE_EXIT
      End If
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
Dim sPartCode As String
Dim iCount As Long
CheckDataInGrid = False

If mCArray.ItemCount < 1 Then
   Call GetResMsg(0, GetMsg(Require_Data_InGrid, "พัสดุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   If grdEX.enabled Then grdEX.SetFocus
   GoTo BEFORE_EXIT
End If

For i = 1 To mCArray.ItemCount
   If Trim$(mCArray.data(i, CONST_FLAG_DISPOSAL_NAME)) = "" Then
      iCount = iCount + 1
   End If
Next

If iCount = mCArray.ItemCount Then ' check ว่าต้องทำ จน 6 อย่างน้อย 1 รายการ
   Call GetResMsg(0, "กรุณากรอกข้อมูลความเห็นคณะกรรมการ อย่างน้อย 1 รายการ", , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   If cboReason.enabled Then cboReason.SetFocus
   GoTo BEFORE_EXIT
End If

CheckDataInGrid = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckDataInGrid")
   Err.Raise gErrhandler.LastErrNo, "CheckDataInGrid", gErrhandler.LastErrMsg
End Function

Private Sub ClearData_Detail()
On Error GoTo ErrHandle

txtPart_Code.tag = ""
txtPart_Code.Text = ""
txtPart_Name.Text = ""
txtQuantity.Text = ""
txtPrice.Text = ""
txtCurrentPrice.Text = ""
txtLast_Sale_Price.Text = ""
txtOpinion_ReMark.Text = ""


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearData_Detail")
   Err.Raise gErrhandler.LastErrNo, "ClearData_Detail", gErrhandler.LastErrMsg
End Sub

Private Sub Lock_ForEdit(blnLock As Boolean)
On Error GoTo ErrHandle

If Not blnLock Then
   txtCurrentPrice.Locked = True: txtCurrentPrice.TabStop = False
   txtLast_Sale_Price.Locked = True: txtLast_Sale_Price.TabStop = False
   txtOpinion_ReMark.Locked = True: txtOpinion_ReMark.TabStop = False
   cboReason.enabled = False
   CmdDetailSave.enabled = False
   cboCommitee1.enabled = False: cboCommitee1.TabStop = False
   cboCommitee2.enabled = False: cboCommitee2.TabStop = False
   cboCommitee3.enabled = False: cboCommitee3.TabStop = False
   MskDate(0).enabled = False: MskDate(1).enabled = False
   cmdCalen(0).enabled = False: cmdCalen(1).enabled = False
   
Else
   txtCurrentPrice.Locked = False: txtCurrentPrice.TabStop = True
   txtLast_Sale_Price.Locked = False: txtLast_Sale_Price.TabStop = True
   txtOpinion_ReMark.Locked = False: txtOpinion_ReMark.TabStop = True
   cboReason.enabled = True
   CmdDetailSave.enabled = True
   cboCommitee1.enabled = False: cboCommitee1.TabStop = False
   cboCommitee2.enabled = False: cboCommitee2.TabStop = False
   cboCommitee3.enabled = False: cboCommitee3.TabStop = False
   MskDate(1).enabled = True
   cmdCalen(0).enabled = True: cmdCalen(1).enabled = True
   
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Lock_ForEdit")
   Err.Raise gErrhandler.LastErrNo, "Lock_ForEdit", gErrhandler.LastErrMsg
End Sub

Private Sub cmdPrint_Click()  'edit by surachai 12/04/2004
On Error GoTo ErrHandle
    If Not mLock.LockUI Then
        Exit Sub
    End If
Dim Errcode As Long
Dim mClsReport As clsReport
Dim sDateTime As String, sDocDate As String
Dim sOrg_name As String


If Trim$(MskDate(1).Text) = gConstMskDate Then
   Call GetResMsg(0, "ไม่สามารถพิมพ์ได้เนื่องจากยังไม่ได้ทำ จน.6", , vbInformation, MSG_TITLE_INFORMATION)
   GoTo BEFORE_EXIT
End If
    
sDateTime = GetServerUserDate
 
 sOrg_name = "ศูนย์เครื่องจักรกล " & gUser.Org_Name & " " & gUser.Parent_Org_Name
 sOrg_name = sOrg_name & " รหัส " & gUser.Org_Code & "-" & gUser.Org_SubCode
    
    Set mClsReport = New ClsRptEMSF818
'************** load form preview *******************
    Load frmPreview
    Set mClsReport.CGridArray = mCArray
    Set mClsReport.VSPrinter = frmPreview.mSVSP
    
    Call mClsReport.AddParam(sDateTime, "DATETIME")
    Call mClsReport.AddParam(sOrg_name, "ORG_NAME")
    Call mClsReport.AddParam(Trim$(txtDocNo.Text), "DOC_NO")
    If Trim$(MskDate(1).Text) = gConstMskDate Then sDocDate = "" Else sDocDate = MskDate(1).Text
    Call mClsReport.AddParam(sDocDate, "DOC_DATE")
    
    Call mClsReport.AddParam(Trim$(cboCommitee1.Text), "COMMITTE_1")
    Call mClsReport.AddParam(Trim$(cboCommitee2.Text), "COMMITTE_2")
    Call mClsReport.AddParam(Trim$(cboCommitee3.Text), "COMMITTE_3")
    
    Call mClsReport.AddParam(Trim$(txtPosition1.Text), "POSITION_1")
    Call mClsReport.AddParam(Trim$(txtPosition2.Text), "POSITION_2")
    Call mClsReport.AddParam(Trim$(txtPosition3.Text), "POSITION_3")

'************* Preview Report *********************
   If Not mClsReport.Previews(Errcode) Then GoTo BEFORE_EXIT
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
Dim Errcode As Long

If Not Validate_Master Then GoTo BEFORE_EXIT
sDocNo = Trim$(txtDocNo.Text)
If mScreenMasterMode.Mode = edit Then
   If Not Update_ToDB Then GoTo BEFORE_EXIT
End If

mScreenMasterMode.Mode = Initial
Call bSetUI(mScreenMasterMode.Mode)
Call mCArray.Clear
Call mCGridEx.Rebind
txtDocNo.Text = sDocNo
If Not LoadData(Errcode, "E", sDocNo) Then GoTo BEFORE_EXIT
Call Chk_Enable_Master(Errcode)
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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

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
   If Not frmEMSS818 Is Nothing Then Set frmEMSS818 = Nothing
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
Set mLock = New clsLockUI
Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   '!!! Must Call ControlPermission Before InitForm_Stype !!!
   Call ControlPermission
   Call InitForm_Style(Me, True, True, False)

   mScreenMasterMode.Mode = Initial
   Call bSetUI(mScreenMasterMode.Mode)
   Call InitGrid
   Call InitFormatStyles
   Call LoadCombo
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

Private Sub LoadCombo()
On Error GoTo ErrHandle

cboReason.Clear
cboReason.AddItem "ควรจำหน่าย"
cboReason.AddItem "ควรระงับ"
cboReason.AddItem ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadCombo")
   Err.Raise gErrhandler.LastErrNo, "LoadCombo", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim colNew As JSColumn
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Call Grid_Init_Default(grdEX, False, True, True)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "ยี่ห้อ", 2, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "ชื่อยี่ห้อ", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "พัสดุ", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "ชื่อพัสดุ", 4, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน", 2, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 2, jgexAlignCenter, jgexNoButton)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "ราคาซื้อหรือได้มา", 2, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาที่เหลือในปัจจุบัน", 3, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาขายทอดตลาดครั้งสุดท้าย", 3, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ควรจำหน่าย/ระงับ", 3, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ความเห็น", 4, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "JN5_D_ID", 0, jgexAlignCenter, jgexNoButton, , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PART_ID", 0, jgexAlignCenter, jgexNoButton, , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "FLAG_DISPOSAL", 0, jgexAlignCenter, jgexNoButton, , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "FLAG_APPROVE", 0, jgexAlignCenter, jgexNoButton, , False)

m_TotalWidth = 16

Call CrateGrid(grdEX, m_GXColumns, m_TotalWidth)

Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray
Call mCArray.init(CONST_COL_COUNT)
Call mCGridEx.InitObject(grdEX, mCArray, , False)

mCGridEx.AutoSortColumn = False
mCGridEx.NotColumnResize = True
mCGridEx.NotOverideRowFormat = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function bSetUI(enScrMode As Enum_ScrMode) As Boolean
On Error GoTo ErrHandle
Dim UI As control
   Select Case enScrMode
      Case Enum_ScrMode.Initial
               
         cmdEdit.Visible = False
         cmdSearch.Visible = True
         cmdExit.Visible = True
         cmdSave.Visible = False
         cmdCancel.Visible = False
         cmdDelete.Visible = False
         cmdPrint.Visible = False
             
         For Each UI In Controls
            If TypeOf UI Is SmartTextBox Then
               If UI.Name <> txtDocNo.Name Then
                  UI.Locked = True
                  UI.TabStop = False
                  UI.Text = ""
                  UI.tag = ""
               Else
                  UI.Locked = False
                  UI.TabStop = True
               End If
            ElseIf TypeOf UI Is ComboBox Then
               UI.enabled = False
            ElseIf TypeOf UI Is ComboSelect Then
                  UI.Locked = True
                  UI.Text = ""
            ElseIf TypeOf UI Is MaskEdBox Then
               UI.enabled = False
               If UI.Name = "mskDate" Then
                  UI.Text = gConstMskDate
                  UI.tag = ""
               End If
            ElseIf TypeOf UI Is CommandButton Then
               If UI.Name = cmdSearch.Name Then
                  UI.enabled = cBoolTag(UI.tag)  'True
               ElseIf UI.Name = cmdExit.Name Then
                  UI.enabled = True
               ElseIf UI.Name = "cmdFind" Then
                  If UI.Index = 1 Then
                     UI.enabled = cBoolTag(UI.tag)  'True
                  Else
                     UI.enabled = False
                  End If
               Else
                  UI.enabled = False
               End If
            End If
         Next
      Case Enum_ScrMode.Add

      Case Enum_ScrMode.edit
      
         cmdEdit.Visible = True
         cmdSearch.Visible = False
         cmdExit.Visible = False
         cmdSave.Visible = True
         cmdCancel.Visible = True
         cmdDelete.Visible = False
         cmdPrint.Visible = False
      
         For Each UI In Controls
            If TypeOf UI Is SmartTextBox Then
               If UI.Name <> txtUsrCreate.Name And UI.Name <> txtUsrCreateDate.Name And _
                  UI.Name <> txtUsrUpdate.Name And UI.Name <> txtUsrUpdateDate.Name And _
                  UI.Name <> txtYear.Name And UI.Name <> txtPart_Code.Name And _
                  UI.Name <> txtPart_Name.Name And UI.Name <> txtPrice.Name And UI.Name <> txtDocNo.Name And _
                  UI.Name <> txtPosition1.Name And UI.Name <> txtPosition2.Name And UI.Name <> txtPosition3.Name Then
                     UI.Locked = False
                     UI.TabStop = True
               Else
                  UI.Locked = True
                  UI.TabStop = False
               End If
            ElseIf TypeOf UI Is ComboBox Then
               UI.enabled = True
            ElseIf TypeOf UI Is ComboSelect Then
                  UI.Locked = False
            ElseIf TypeOf UI Is MaskEdBox Then
               UI.enabled = True
            ElseIf TypeOf UI Is CommandButton Then
               If UI.Name = cmdSave.Name Or UI.Name = cmdCancel.Name Or UI.Name = "cmdCalen" Then
                  UI.enabled = True
               ElseIf UI.Name = "cmdFind" Then
                  If UI.Index = 1 Then
                     UI.enabled = False
                  Else
                     UI.enabled = False
                  End If
               Else
                  UI.enabled = False
               End If
            End If
         Next
   
   End Select
   
   cmdCalen(0).enabled = False
   
   'cmdPrint.Enabled = True 'edit by surachai 12/04/2004 ยังไม่เสร็จนะครับแค่เอามาลองปุ่มดูเฉยๆ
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

   Call FillData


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

Call FillData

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

Private Sub InitFormatStyles()
On Error GoTo ErrHandle
Dim fscustom As JSFormatStyle

  Set fscustom = grdEX.FormatStyles.Add("Cancel")
      'fscustom.ForeColor = vbRed
      fscustom.BackColor = &HE2D9BA
  Set fscustom = grdEX.FormatStyles.Add("Normal")
      fscustom.ForeColor = vbBlack
      fscustom.BackColor = vbWhite
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitFormatStyles")
   Err.Raise gErrhandler.LastErrNo, "InitFormatStyles", gErrhandler.LastErrMsg
End Sub

Private Sub grdEX_RowFormat(RowBuffer As GridEX20.JSRowData)
On Error GoTo ErrHandle

If Trim$(mCArray.data(RowBuffer.RowIndex, CONST_FLAG_APPROVE)) = FLAG_Y Then
   RowBuffer.RowStyle = "Cancel"
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdEX_RowFormat")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_GotFocus(Index As Integer)
On Error GoTo ErrHandle

Call SetHighLightMaskEdBox(MskDate(Index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtCurrentPrice_GotFocus()
On Error GoTo ErrHandle

Call SetReplaceFormatNumberTextBox(txtCurrentPrice, 2, False)
Call SetHighLightTextBox(txtCurrentPrice)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCurrentPrice_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtCurrentPrice_LostFocus()
On Error GoTo ErrHandle

Call SetReplaceFormatNumberTextBox(txtCurrentPrice, 2, True)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCurrentPrice_LostFocus")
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
Dim Errcode As Long

If KeyCode = vbKeyReturn Then
   If mScreenMasterMode.Mode = Initial Then
      If Trim$(txtDocNo.Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, "เลขที่บันทึกข้อความ จน.5"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtDocNo.enabled Then txtDocNo.SetFocus
         GoTo BEFORE_EXIT
      Else
         If Not (cmdSearch.enabled Or cBoolTag(cmdSearch.tag)) Then
            Call ShowMsgbox_NoPermission(TITLE_NAME)
            GoTo BEFORE_EXIT
         End If
         Call bSetUI(mScreenMasterMode.Mode)
         sCode = Trim$(txtDocNo.Text)
         If Not LoadData(Errcode, "E", sCode) Then GoTo BEFORE_EXIT
            Call Chk_Enable_Master(Errcode)
            Call FillData
      End If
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

Private Sub Chk_Enable_Master(ByVal Errcode As Long)
On Error GoTo ErrHandle

If Errcode = ERR_CODE_NO_DATA Or Errcode = RET_DATA_NOT_FOUND Then
   cmdEdit.enabled = False
   cmdSearch.enabled = cBoolTag(cmdSearch.tag)     'True
   cmdEdit.Visible = False
   cmdSearch.Visible = True
   cmdDelete.Visible = False
   cmdDelete.enabled = False
   cmdPrint.Visible = False
   cmdPrint.enabled = False
Else
   cmdEdit.enabled = cBoolTag(cmdEdit.tag)   'True
   cmdSearch.enabled = cBoolTag(cmdSearch.tag)     'True
   cmdEdit.Visible = True
   cmdSearch.Visible = True
   cmdDelete.Visible = True
   cmdDelete.enabled = cBoolTag(cmdDelete.tag)    'True
   cmdPrint.Visible = True
   cmdPrint.enabled = cBoolTag(cmdPrint.tag)   'True
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Chk_Enable_Master")
   Err.Raise gErrhandler.LastErrNo, "Chk_Enable_Master", gErrhandler.LastErrMsg
End Sub

Private Sub txtLast_Sale_Price_GotFocus()
On Error GoTo ErrHandle

Call SetReplaceFormatNumberTextBox(txtLast_Sale_Price, 2, False)
Call SetHighLightTextBox(txtLast_Sale_Price)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtLast_Sale_Price_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtLast_Sale_Price_LostFocus()
On Error GoTo ErrHandle

Call SetReplaceFormatNumberTextBox(txtLast_Sale_Price, 2, True)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtLast_Sale_Price_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtOpinion_ReMark_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtOpinion_ReMark)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtOpinion_ReMark_GotFocus")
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
