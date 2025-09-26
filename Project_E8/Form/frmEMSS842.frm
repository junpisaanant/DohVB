VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS842 
   Appearance      =   0  'Flat
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7950
   ClientLeft      =   -735
   ClientTop       =   915
   ClientWidth     =   15240
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7950
   ScaleWidth      =   15240
   ShowInTaskbar   =   0   'False
   Begin VB.Frame fraButtom 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "Frame4"
      Height          =   510
      Left            =   120
      TabIndex        =   23
      Top             =   6570
      Width           =   11565
      Begin VB.CommandButton CmdCancel_Confirm 
         Caption         =   "ยกเลิกยืนยันการรับของ"
         Height          =   375
         Left            =   6630
         TabIndex        =   53
         Top             =   45
         Width           =   1815
      End
      Begin VB.CommandButton cmdConfirm 
         Caption         =   "ยืนยันการรับของ"
         Height          =   375
         Left            =   5175
         TabIndex        =   17
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "ออก"
         Height          =   375
         Left            =   10200
         TabIndex        =   20
         Top             =   45
         Width           =   1215
      End
      Begin VB.CommandButton cmdAdd 
         Caption         =   "เพิ่ม"
         Height          =   375
         Left            =   0
         TabIndex        =   13
         Top             =   45
         Width           =   1215
      End
      Begin VB.CommandButton cmdEdit 
         Caption         =   "แก้ไข"
         Height          =   375
         Left            =   1260
         TabIndex        =   14
         Top             =   45
         Width           =   1215
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "ลบ"
         Height          =   375
         Left            =   2520
         TabIndex        =   15
         Top             =   45
         Width           =   1215
      End
      Begin VB.CommandButton cmdSave 
         Caption         =   "บันทึก"
         Height          =   375
         Left            =   8880
         TabIndex        =   18
         Top             =   45
         Width           =   1215
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ยกเลิก"
         Height          =   375
         Left            =   10200
         TabIndex        =   19
         Top             =   45
         Width           =   1215
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   375
         Left            =   3840
         TabIndex        =   16
         Top             =   45
         Width           =   1215
      End
   End
   Begin VB.Frame fraMain 
      BackColor       =   &H00FFFFFF&
      Height          =   6630
      Left            =   90
      TabIndex        =   21
      Top             =   -75
      Width           =   11610
      Begin VB.Frame fra_2 
         BackColor       =   &H00F6CB8E&
         Caption         =   "fra_2"
         Height          =   4065
         Left            =   120
         TabIndex        =   30
         Top             =   2070
         Width           =   11295
         Begin VB.CommandButton cmdAddDetail 
            Caption         =   "เพิ่มรายการ"
            Height          =   315
            Left            =   9990
            TabIndex        =   10
            Top             =   2940
            Width           =   1215
         End
         Begin VB.CommandButton cmdDeleteDetail 
            Caption         =   "ลบรายการ"
            Height          =   315
            Left            =   9990
            TabIndex        =   12
            Top             =   3690
            Width           =   1215
         End
         Begin VB.CommandButton cmdEditDetail 
            Caption         =   "แก้ไขรายการ"
            Height          =   315
            Left            =   9990
            TabIndex        =   11
            Top             =   3315
            Width           =   1215
         End
         Begin GridEX20.GridEX grdEX 
            Height          =   2835
            Left            =   30
            TabIndex        =   8
            Top             =   0
            Width           =   11265
            _ExtentX        =   19870
            _ExtentY        =   5001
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
            FormatStyle(1)  =   "frmEMSS842.frx":0000
            FormatStyle(2)  =   "frmEMSS842.frx":015C
            FormatStyle(3)  =   "frmEMSS842.frx":020C
            FormatStyle(4)  =   "frmEMSS842.frx":02C0
            FormatStyle(5)  =   "frmEMSS842.frx":0398
            FormatStyle(6)  =   "frmEMSS842.frx":0450
            ImageCount      =   0
            PrinterProperties=   "frmEMSS842.frx":0530
         End
         Begin EMS.SmartTextBox txtTime_Year 
            Height          =   315
            Left            =   660
            TabIndex        =   33
            Top             =   3030
            Width           =   915
            _ExtentX        =   1614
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
         Begin EMS.SmartTextBox txtDoh_No 
            Height          =   315
            Left            =   2700
            TabIndex        =   34
            TabStop         =   0   'False
            Top             =   3030
            Width           =   1280
            _ExtentX        =   2249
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
         Begin EMS.SmartTextBox txtDoh_Name 
            Height          =   315
            Left            =   4020
            TabIndex        =   35
            Top             =   3030
            Width           =   5865
            _ExtentX        =   10345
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
         Begin EMS.SmartTextBox txtgridRemark 
            Height          =   315
            Left            =   2700
            TabIndex        =   9
            Top             =   3400
            Width           =   7185
            _ExtentX        =   12674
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
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเหตุ "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1950
            TabIndex        =   49
            Top             =   3460
            Width           =   720
         End
         Begin VB.Label Label24 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "เครื่องจักรกล "
            ForeColor       =   &H00C00000&
            Height          =   195
            Left            =   1725
            TabIndex        =   32
            Top             =   3090
            Width           =   960
         End
         Begin VB.Label Label28 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ครั้งที่ "
            ForeColor       =   &H00C00000&
            Height          =   195
            Left            =   210
            TabIndex        =   31
            Top             =   3090
            Width           =   420
         End
      End
      Begin VB.Frame frabutt 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "&H00E0E0E0&"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1830
         Left            =   30
         TabIndex        =   24
         Top             =   120
         Width           =   11475
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   2
            Left            =   7260
            Picture         =   "frmEMSS842.frx":0708
            Style           =   1  'Graphical
            TabIndex        =   51
            TabStop         =   0   'False
            Top             =   570
            Width           =   365
         End
         Begin VB.ComboBox cboDis 
            Height          =   315
            Left            =   2295
            TabIndex        =   3
            Top             =   570
            Width           =   2115
         End
         Begin EMS.SmartTextBox txtYear 
            Height          =   315
            Left            =   2295
            TabIndex        =   1
            Top             =   210
            Width           =   1005
            _ExtentX        =   1773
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
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   0
            Left            =   7260
            Picture         =   "frmEMSS842.frx":0E08
            Style           =   1  'Graphical
            TabIndex        =   37
            TabStop         =   0   'False
            Top             =   210
            Width           =   365
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Index           =   0
            Left            =   11030
            TabIndex        =   36
            TabStop         =   0   'False
            Top             =   210
            Width           =   405
         End
         Begin EMS.SmartTextBox txtRemark 
            Height          =   315
            Left            =   2295
            TabIndex        =   7
            Top             =   1305
            Width           =   8670
            _ExtentX        =   15293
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
         Begin EMS.SmartTextBox txtP126_Doc_No 
            Height          =   315
            Left            =   2295
            TabIndex        =   5
            Top             =   930
            Width           =   2085
            _ExtentX        =   3678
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
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   1
            Left            =   7260
            Picture         =   "frmEMSS842.frx":1508
            Style           =   1  'Graphical
            TabIndex        =   26
            TabStop         =   0   'False
            Top             =   930
            Width           =   365
         End
         Begin MSMask.MaskEdBox MskDate 
            Height          =   315
            Index           =   1
            Left            =   6075
            TabIndex        =   6
            Top             =   930
            Width           =   1155
            _ExtentX        =   2037
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtDoc_No 
            Height          =   315
            Left            =   8865
            TabIndex        =   0
            Top             =   210
            Width           =   2130
            _ExtentX        =   3757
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
         Begin MSMask.MaskEdBox MskDate 
            Height          =   315
            Index           =   0
            Left            =   6075
            TabIndex        =   2
            Top             =   210
            Width           =   1155
            _ExtentX        =   2037
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox MskDate 
            Height          =   315
            Index           =   2
            Left            =   6075
            TabIndex        =   4
            Top             =   570
            Width           =   1155
            _ExtentX        =   2037
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่จำหน่าย "
            ForeColor       =   &H00C00000&
            Height          =   195
            Left            =   5130
            TabIndex        =   52
            Top             =   630
            Width           =   930
         End
         Begin VB.Label Label16 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ประจำปีงบประมาณ"
            ForeColor       =   &H00C00000&
            Height          =   195
            Left            =   915
            TabIndex        =   50
            Top             =   270
            Width           =   1305
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่บันทึก "
            ForeColor       =   &H000000FF&
            Height          =   195
            Left            =   8010
            TabIndex        =   39
            Top             =   270
            Width           =   840
         End
         Begin VB.Label Label15 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่บันทึก "
            ForeColor       =   &H00C00000&
            Height          =   195
            Left            =   5265
            TabIndex        =   38
            Top             =   270
            Width           =   795
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่ พ.1-26"
            ForeColor       =   &H00C00000&
            Height          =   195
            Left            =   1350
            TabIndex        =   25
            Top             =   990
            Width           =   870
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ พ.1-26 "
            ForeColor       =   &H00C00000&
            Height          =   195
            Left            =   5175
            TabIndex        =   29
            Top             =   990
            Width           =   870
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วิธีจำหน่าย"
            ForeColor       =   &H00C00000&
            Height          =   195
            Left            =   1470
            TabIndex        =   28
            Top             =   630
            Width           =   750
         End
         Begin VB.Label Label29 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเหตุ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1545
            TabIndex        =   27
            Top             =   1360
            Width           =   675
         End
      End
      Begin VB.Frame fra_User 
         BackColor       =   &H00FFFFFF&
         Height          =   405
         Left            =   60
         TabIndex        =   40
         Top             =   6180
         Width           =   11415
         Begin EMS.SmartTextBox txtCreate_DateTime 
            Height          =   315
            Left            =   3930
            TabIndex        =   41
            Top             =   60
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
         Begin EMS.SmartTextBox txtUpdate_DateTime 
            Height          =   315
            Left            =   9645
            TabIndex        =   42
            Top             =   60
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
         Begin EMS.SmartTextBox txtCreate_User 
            Height          =   315
            Left            =   1050
            TabIndex        =   43
            Top             =   60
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
         Begin EMS.SmartTextBox txtUpdate_User 
            Height          =   315
            Left            =   6675
            TabIndex        =   44
            Top             =   60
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
            Left            =   8250
            TabIndex        =   48
            Top             =   105
            Width           =   1365
         End
         Begin VB.Label Label10 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้แก้ไข "
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   5595
            TabIndex        =   47
            Top             =   90
            Width           =   1050
         End
         Begin VB.Label Label9 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง "
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   -30
            TabIndex        =   46
            Top             =   105
            Width           =   1050
         End
         Begin VB.Label Label8 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง "
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   2760
            TabIndex        =   45
            Top             =   105
            Width           =   1140
         End
      End
      Begin VB.Frame fraUserDate 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   330
         Left            =   135
         TabIndex        =   22
         Top             =   6210
         Width           =   11310
      End
      Begin VB.Shape ShapeBackGround 
         BackColor       =   &H00000000&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00000000&
         FillColor       =   &H00F6CB8E&
         FillStyle       =   0  'Solid
         Height          =   4200
         Left            =   60
         Top             =   1980
         Width           =   11415
      End
   End
End
Attribute VB_Name = "frmEMSS842"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS842"
Private Const SCREEN_ID = "EMSS842"
Private Const TITLE_NAME = "บันทึกข้อมูลการจำหน่าย โดยวิธีอื่น"

Private Const MAIN_WIDTH = 11550
Private Const MAIN_HEIGHT = 6630
Private Const MAIN_TOP = -45
Private Const MAIN_LEFT = 90
'############# command #####################
Private Const FBUTTOM_WIDTH = 11445
Private Const FBUTTOM_HEIGHT = 510
Private Const FBUTTOM_TOP = 6660
Private Const FBUTTOM_LEFT = 90
'############### Shape Back Ground #########
Private Const SHAPE_WIDTH = 11415
Private Const SHAPE_HEIGHT = 4200
Private Const SHAPE_TOP = 1980
Private Const SHAPE_LEFT = 60
'############## TAB CONTROL ################
Private Const TAB_WIDTH = 2580
Private Const TAB_HEIGHT = 375
Private Const TAB_TOP = 2325
Private Const TAB_LEFT = 135

'############# fra_1 fra_2 #####################
Private Const FRA_CONTROL_WIDTH = 11295
Private Const FRA_CONTROL_HEIGHT = 4065
Private Const FRA_CONTROL_TOP = 2070
Private Const FRA_CONTROL_LEFT = 120

Private Const CONST_COL_COUNT = 13
Private Const CONST_NO = 0
Private Const CONST_TIMES_YEAR = 1 '  ครั้งที่ / ปี
Private Const CONST_DOH_NO = 2 '   หมายเลขเครื่องจักรกล
Private Const CONST_DOH_NAME = 3 ' รายละเอียดเครื่องจักรกล
Private Const CONST_REMARK = 4 ' หมายเหตุ
Private Const CONST_DISPOSAL_D_ID = 5 ' Id ของ DISPOSAL_D
Private Const CONST_DISPOSAL_ID = 6 ' Id ของ DISPOSAL
Private Const CONST_APPROVE_ID = 7 '  Id ของ APPROVE_ID
Private Const CONST_DOH_ID = 8 '   ID เครื่องจักรกล
Private Const CONST_JN2_ID = 9 '   ID ของ จน.2
Private Const CONST_ESTIMATE_VALUE = 10 ' ราคาประเมินตามจน.2
Private Const CONST_PRICE_MIN = 11 '   ประเมินราคาขั้นต่ำ
Private Const CONST_PRICE_SALES = 12 ' ราคาขาย

Private Type TypeMode
   Mode As Enum_ScrMode
End Type

Private mScreenMasterMode As TypeMode
Private mScreenDetailMode As TypeMode
Private mCGridEx  As CGridEX
Private mCArray  As CgrdArray
Private mEDocNo As String
Private Type TypeDisPosal
    DISPOSAL_METHOD_ID As String
    DISPOSAL_METHOD_NAME As String
End Type
Private mArDisPosal() As TypeDisPosal
Private mDisPosalIndex As String  ' เก็บ  current ListIndex ของ วิธีจำหน่าย
Private mOBJECT_CODE As String
Private mInPopBudgetYear As String
Public Property Let gOBJECT_CODE(pData As String)
      mOBJECT_CODE = pData
End Property

Private Sub cboDis_Change()
On Error GoTo ErrHandle

   
   mCArray.Clear
   mCGridEx.Rebind
   Call FillData

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboDis_Change")
   Err.Raise gErrhandler.LastErrNo, "cboDis_Change", gErrhandler.LastErrMsg
End Sub

Private Sub cboDis_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   mCArray.Clear
   mCGridEx.Rebind
   Call FillData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboDis_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboDis_LostFocus()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim i As Long

If cboDis.listindex = -1 Then
   For i = 0 To UBound(mArDisPosal)
      If Trim$(mArDisPosal(i).DISPOSAL_METHOD_NAME) = Trim$(cboDis.Text) Then
         cboDis.listindex = i
         GoTo BEFORE_EXIT
      End If
   Next
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboDis_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   mScreenMasterMode.Mode = Add
   mScreenDetailMode.Mode = Initial
   Call mCArray.Clear
   Call mCGridEx.Rebind
   Call bSetUI(mScreenMasterMode.Mode)
   mLock.UnlockUI
   If txtDoc_No.enabled Then txtDoc_No.SetFocus
   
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

Private Sub Case_AddData()
On Error GoTo ErrHandle
   cmdAddDetail.enabled = False
   cmdEditDetail.enabled = True
   cmdDeleteDetail.enabled = True
   'cmdFind(1).enabled = True
   cmdEditDetail.Caption = "บันทึกรายการ"
   cmdDeleteDetail.Caption = "ยกเลิกรายการ"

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

'mScreenDetailMode.Mode = Add
'Call ClearData_Detail
'Call Case_AddData
'Call Lock_ForEdit(True, False)
'mLock.UnlockUI
'If cmdFind(1).enabled Then cmdFind(1).SetFocus
   Call ShowPopUpTime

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
   Dim blnNotEditData As Boolean
   Dim blnEdit As Boolean
   Dim errcode As Long
   If mScreenMasterMode.Mode = edit Then blnEdit = True Else blnEdit = False
   mScreenMasterMode.Mode = Initial
   Call bSetUI(mScreenMasterMode.Mode)
   cmdEditDetail.Caption = "แก้ไขรายการ"
   cmdDeleteDetail.Caption = "ลบรายการ"
   Call mCArray.Clear
   Call mCGridEx.Rebind
   If blnEdit Then
      txtDoc_No.Text = mEDocNo
      If Not LoadData(errcode, "E", mEDocNo, blnNotEditData) Then GoTo BEFORE_EXIT
      Call Chk_Enable_Master(errcode)
      Call FillData
      Call CheckNotEditData(blnNotEditData)
   Else
      txtDoc_No.Text = ""
   End If
   mLock.UnlockUI
   If txtDoc_No.enabled Then txtDoc_No.SetFocus
   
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

Private Sub Chk_Enable_Master(ByVal errcode As Long)
On Error GoTo ErrHandle

If errcode = RET_DATA_NOT_FOUND Then
   cmdAdd.Visible = True: cmdAdd.enabled = cBoolTag(cmdAdd.tag)    'True
   cmdEdit.Visible = False: cmdEdit.enabled = False
   cmdDelete.Visible = False: cmdDelete.enabled = False
   cmdSearch.Visible = True: cmdSearch.enabled = cBoolTag(cmdSearch.tag)     'True
   cmdSave.Visible = False: cmdSave.enabled = False
   cmdCancel.Visible = False: cmdCancel.enabled = False
   cmdExit.Visible = True: cmdExit.enabled = True
   cmdConfirm.Visible = False: cmdConfirm.enabled = False
   CmdCancel_Confirm.Visible = False: CmdCancel_Confirm.enabled = False
Else
   cmdAdd.Visible = True: cmdAdd.enabled = cBoolTag(cmdAdd.tag)   'True
   cmdEdit.Visible = True: cmdEdit.enabled = cBoolTag(cmdEdit.tag)     'True
   cmdDelete.Visible = True: cmdDelete.enabled = cBoolTag(cmdDelete.tag)    'True
   cmdSearch.Visible = True: cmdSearch.enabled = cBoolTag(cmdSearch.tag)     'True
   cmdSave.Visible = False: cmdSave.enabled = False
   cmdCancel.Visible = False: cmdCancel.enabled = False
   cmdExit.Visible = True: cmdExit.enabled = True
   cmdConfirm.Visible = True: cmdConfirm.enabled = cBoolTag(cmdConfirm.tag)    'True
   CmdCancel_Confirm.Visible = True: CmdCancel_Confirm.enabled = False
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Chk_Enable_Master")
   Err.Raise gErrhandler.LastErrNo, "Chk_Enable_Master", gErrhandler.LastErrMsg
End Sub

Private Sub CmdCancel_Confirm_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim blnNotEditData As Boolean
Dim sDocNo As String
Dim errcode As Long
If MsgBox("ต้องการยกเลิกปรับปรุงทะเบียน หรือไม่?", vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
If Not ConfirmToDB("R", "ไม่สามารถยกเลิกปรับปรุงทะเบียนได้") Then GoTo BEFORE_EXIT
sDocNo = Trim$(txtDoc_No.Text)
mScreenMasterMode.Mode = Initial
Call bSetUI(mScreenMasterMode.Mode)
Call mCArray.Clear
Call mCGridEx.Rebind
txtDoc_No.Text = sDocNo
If Not LoadData(errcode, "E", sDocNo, blnNotEditData) Then GoTo BEFORE_EXIT
Call Chk_Enable_Master(errcode)
Call CheckNotEditData(blnNotEditData)
mLock.UnlockUI
If txtDoc_No.enabled Then txtDoc_No.SetFocus


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "CmdCancel_Confirm_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdConfirm_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

If MsgBox("ต้องการปรับปรุงทะเบียน หรือไม่?", vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
If Not ConfirmToDB("C", "ไม่สามารถปรับปรุงทะเบียนได้") Then GoTo BEFORE_EXIT
cmdAdd.enabled = cBoolTag(cmdAdd.tag)  'True
cmdEdit.enabled = False
cmdDelete.enabled = False
cmdExit.enabled = True
cmdConfirm.enabled = False
CmdCancel_Confirm.enabled = cBoolTag(CmdCancel_Confirm.tag)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdConfirm_Click")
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

Call ClickCalendar(MskDate(Index))
If Not mLock Is Nothing Then mLock.UnlockUI
MskDate(Index).SetFocus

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

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

If MsgBox(GetMsg(Delete_Data_Confirm, TITLE_NAME), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then GoTo BEFORE_EXIT
If Not Delete_ToDB Then GoTo BEFORE_EXIT
mScreenMasterMode.Mode = Initial
mScreenDetailMode.Mode = Initial
Call bSetUI(mScreenMasterMode.Mode)
Call mCArray.Clear
Call mCGridEx.Rebind
txtDoc_No.Text = ""
mLock.UnlockUI
If txtDoc_No.enabled Then txtDoc_No.SetFocus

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
   If grdEX.enabled Then grdEX.SetFocus
   GoTo BEFORE_EXIT
End If

'************** Mode Delete **********
If grdEX.Row > 0 Then
   If mCArray.ItemCount > 0 Then
      iRow = grdEX.Row
      If MsgBox(GetMsg(Delete_Data_Confirm, "เครื่องจักรกล " & txtDoh_No.Text & " "), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
         mCArray.Remove grdEX.RowIndex(grdEX.Row)
         Call ListOrderSeq
         mCGridEx.Rebind
         If grdEX.ItemCount <> 0 Then
           grdEX.Row = iRow
         End If
         Call Chk_Enable_Cmd_Detail
         Call FillData
         mLock.UnlockUI
         If grdEX.enabled Then grdEX.SetFocus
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
   mScreenMasterMode.Mode = edit
   mScreenDetailMode.Mode = Initial
   Call bSetUI(mScreenMasterMode.Mode)
   Call Chk_Enable_Cmd_Detail
   Call FillData
   mEDocNo = Trim$(txtDoc_No.Text)
   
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

Private Sub FillData()
On Error GoTo ErrHandle
Dim sMachine As String, sMachineID As String

If mCArray.ItemCount > 0 Then
     txtTime_Year.Text = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_TIMES_YEAR))
     txtTime_Year.tag = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_APPROVE_ID))
     sMachine = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_DOH_NO))
     sMachineID = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_DOH_ID))
     txtDoh_No.Text = sMachine
     txtDoh_No.tag = sMachineID
     txtDoh_Name.Text = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_DOH_NAME))
     txtDoh_Name.tag = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_JN2_ID))
     txtgridRemark.Text = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_REMARK))
     
     If mScreenMasterMode.Mode <> Initial Then
         Call Lock_ForEdit(True, True, False)
     Else
         Call Lock_ForEdit(False, False)
     End If
Else
     
     Call ClearData_Detail
     If mScreenMasterMode.Mode <> Initial Then
         Call Lock_ForEdit(False, True)
     Else
         Call Lock_ForEdit(False, False)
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

txtTime_Year.Text = ""
txtTime_Year.tag = ""
txtDoh_No.Text = ""
txtDoh_Name.Text = ""
txtgridRemark.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearData_Detail")
   Err.Raise gErrhandler.LastErrNo, "ClearData_Detail", gErrhandler.LastErrMsg
End Sub

Private Sub Lock_ForEdit(blnLock As Boolean, ByVal EnabledCmdAdd As Boolean, Optional ByVal blnFind As Boolean = True)
On Error GoTo ErrHandle

cmdAddDetail.enabled = EnabledCmdAdd
If Not blnLock Then
   cmdDeleteDetail.enabled = False
   cmdEditDetail.enabled = False
   'cmdFind(1).enabled = False
   txtgridRemark.Locked = True: txtgridRemark.TabStop = False
Else
   cmdDeleteDetail.enabled = True
   cmdEditDetail.enabled = True
   'cmdFind(1).enabled = blnFind
   txtgridRemark.Locked = False: txtgridRemark.TabStop = True
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Lock_ForEdit")
   Err.Raise gErrhandler.LastErrNo, "Lock_ForEdit", gErrhandler.LastErrMsg
End Sub

Private Function Validate_Detail(ByVal blncmdAdd As Boolean) As Boolean
On Error GoTo ErrHandle
Validate_Detail = False
Dim dblPrice As Double

If Trim$(txtTime_Year.Text) = "" Then
   Call GetResMsg(0, GetMsg(Reguire_OptionButton, "ครั้งที่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   If txtTime_Year.enabled Then txtTime_Year.SetFocus
   GoTo BEFORE_EXIT
End If

If blncmdAdd Then
   If mCArray.FindItem(CONST_DOH_NO, Trim$(txtDoh_No.Text)) <> 0 Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, "หมายเลขเครื่องจักรกล"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      'If cmdFind(1).enabled Then cmdFind(1).SetFocus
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
   'If cmdFind(1).enabled Then cmdFind(1).SetFocus
   GoTo BEFORE_EXIT
End If

'************** Mode Edit **********
If Not Validate_Detail(False) Then GoTo BEFORE_EXIT
Call Add_Data_To_Grid(False)
Call FillData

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

Private Sub Add_Data_To_Grid(ByVal blnAdd As Boolean)
On Error GoTo ErrHandle
Dim iRow As Long
Dim pData(CONST_COL_COUNT - 1) As String
   
   pData(CONST_TIMES_YEAR) = Trim$(txtTime_Year.Text)
   pData(CONST_APPROVE_ID) = Trim$(txtTime_Year.tag)
   pData(CONST_DOH_NO) = txtDoh_No.Text
   pData(CONST_DOH_NAME) = Trim(txtDoh_Name.Text)
   pData(CONST_REMARK) = Trim$(txtgridRemark.Text)
   pData(CONST_DOH_ID) = Trim$(txtDoh_No.tag)
   pData(CONST_JN2_ID) = Trim$(txtDoh_Name.tag)
   
If blnAdd Then

   pData(CONST_NO) = grdEX.ItemCount + 1
   pData(CONST_DISPOSAL_D_ID) = ""
   pData(CONST_DISPOSAL_ID) = ""
   mCArray.Add pData
   mCGridEx.Rebind
   grdEX.Row = grdEX.ItemCount

Else

   iRow = grdEX.Row
   mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_TIMES_YEAR) = pData(CONST_TIMES_YEAR)
   mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_APPROVE_ID) = pData(CONST_APPROVE_ID)
   mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_DOH_NO) = pData(CONST_DOH_NO)
   mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_DOH_NAME) = pData(CONST_DOH_NAME)
   mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_PRICE_MIN) = "0.00"
   mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_PRICE_SALES) = "0.00"
   mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_REMARK) = pData(CONST_REMARK)
   mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_ESTIMATE_VALUE) = "0.00"
   mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_DOH_ID) = pData(CONST_DOH_ID)
   mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_JN2_ID) = pData(CONST_JN2_ID)
   mCGridEx.Rebind
   grdEX.Row = iRow
   
End If


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Add_Data_To_Grid")
   Err.Raise gErrhandler.LastErrNo, "Add_Data_To_Grid", gErrhandler.LastErrMsg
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

Private Sub cmdFind_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Index = 0 Then
      Call ShowPopUpDocNo  'หา ครั้งที่ประกาศ
      mLock.UnlockUI
      If txtDoc_No.enabled Then txtDoc_No.SetFocus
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

Private Function ValidateDisPosalMethod() As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim sMethod_Name  As String
ValidateDisPosalMethod = False

If Not Validate_Year(txtYear, True) Then
   mLock.UnlockUI
   txtYear.SetFocus
   GoTo BEFORE_EXIT
End If

If cboDis.listindex = -1 Then
   sMethod_Name = Trim$(cboDis.Text)
   If Trim$(cboDis.Text) = "" Then
      Call GetResMsg(0, GetMsg(Require_Data_Combo, "วิธีจำหน่ายก่อน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboDis.enabled Then cboDis.SetFocus
      GoTo BEFORE_EXIT
   Else
      If UBound(mArDisPosal) > -1 Then
         For i = 0 To UBound(mArDisPosal)
            If Trim$(mArDisPosal(i).DISPOSAL_METHOD_NAME) = Trim$(sMethod_Name) Then
               cboDis.listindex = i
               ValidateDisPosalMethod = True
               GoTo BEFORE_EXIT
            End If
         Next
      End If
         
      Call GetResMsg(0, GetMsg(Invalid_Data, "วิธีจำหน่าย", "กรุณาระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboDis.enabled Then cboDis.SetFocus
      GoTo BEFORE_EXIT
   End If
   
Else

   cboDis.Text = Trim$(mArDisPosal(cboDis.listindex).DISPOSAL_METHOD_NAME)
   
End If

ValidateDisPosalMethod = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateDisPosalMethod")
   Err.Raise gErrhandler.LastErrNo, "ValidateDisPosalMethod", gErrhandler.LastErrMsg
End Function

Private Sub ShowPopUpTime()
On Error GoTo ErrHandle
Dim frm As frmEMSS827
Dim pData() As String
Dim i As Long
Dim n As Long

   If Not ValidateDisPosalMethod Then GoTo BEFORE_EXIT
   
   Set frm = New frmEMSS827
   frm.in_DISPOSAL_METHOD_ID = Trim$(mArDisPosal(cboDis.listindex).DISPOSAL_METHOD_ID)
   frm.in_DISPOSAL_ID = Trim$(txtDoc_No.tag)
   Load frm
   frm.show vbModal
   Unload frm
   If frm.DialogResult <> vbOK Then
      GoTo BEFORE_EXIT
   End If

   For i = 0 To frm.ItemCount - 1
      If frm.isChecked(i) Then
            If val(frm.out_BUDGET_YEAR(i)) > val(txtYear.Text) Then
               Call GetResMsg(0, "ไม่สามารถเพิ่มรายการอนุมัติจำหน่ายเครื่องจักรกลที่มีปีงบประมาณ มากกว่า ปีงบประมาณที่จัดทำเอกสารได้", , vbExclamation, MSG_TITLE_EXCLAMATION)
               GoTo BEFORE_EXIT
            End If
      End If
   Next
   
   n = 0
   For i = 0 To frm.ItemCount - 1
      If frm.isChecked(i) Then
         If mCArray.FindItem(CONST_DOH_NO, frm.out_DOH_NO(i)) <> 0 Then
            'Already exists
         Else
         
            If frm.out_FLAG_HAVE_DIS(i) = "Y" Then
               Call GetResMsg(0, "หมายเลขเครื่องจักรกล " & frm.out_DOH_NO(i) & " ถูกนำไปบันทึกข้อมูลการจำหน่ายโดยวิธีอื่นแล้ว ", , vbExclamation, MSG_TITLE_EXCLAMATION)
               mCArray.Clear
               grdEX.Rebind
               GoTo BEFORE_EXIT
            End If
            
            n = n + 1
            ReDim pData(0 To CONST_COL_COUNT - 1)
            pData(CONST_NO) = mCArray.ItemCount + 1
            pData(CONST_DISPOSAL_D_ID) = ""
            pData(CONST_DISPOSAL_ID) = ""
            pData(CONST_TIMES_YEAR) = frm.out_TIMES_NO(i) & "/" & frm.out_BUDGET_YEAR(i)
            pData(CONST_APPROVE_ID) = frm.out_APPROVE_ID(i)
            pData(CONST_DOH_NO) = frm.out_DOH_NO(i)
            pData(CONST_DOH_NAME) = frm.out_DOH_NAME(i)
            pData(CONST_REMARK) = ""
            pData(CONST_DOH_ID) = frm.out_DOH_ID(i)
            pData(CONST_JN2_ID) = frm.out_JN2_ID(i)
            mCArray.Add pData
            mInPopBudgetYear = frm.out_BUDGET_YEAR(i)
         End If
      End If
   Next
   If n > 0 Then
      mCGridEx.Rebind
      grdEX.Row = grdEX.ItemCount - n + 1
      Call FillData
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpTime")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpTime", gErrhandler.LastErrMsg
End Sub


Private Sub ShowPopUpDocNo()
On Error GoTo ErrHandle
Dim blnNotEditData As Boolean
Dim s_BUDGET_YEAR As String, s_DOC_NO As String
Dim s_DOC_DATE As String, s_DISPOSAL_ID As String
Dim s_CREATE_USER As String, s_CREATE_DATETIME As String
Dim s_UPDATE_USER As String, s_UPDATE_DATETIME As String
Dim errcode As Long
Dim FrmPopUp As frmEMSS841

Set FrmPopUp = New frmEMSS841
   FrmPopUp.gDISPOSAL_METHOD_ID = "0"
   FrmPopUp.gOtherDis = True
FrmPopUp.gEMS842 = True
Load FrmPopUp

FrmPopUp.show vbModal
If FrmPopUp.gConfirm Then
   s_BUDGET_YEAR = FrmPopUp.gBUDGET_YEAR
   s_DOC_NO = FrmPopUp.gDOC_NO
   s_DOC_DATE = FrmPopUp.gDOC_DATE
   s_DISPOSAL_ID = FrmPopUp.gDISPOSAL_ID
   s_CREATE_USER = FrmPopUp.gCREATE_USER
   s_CREATE_DATETIME = FrmPopUp.gCREATE_DATETIME
   s_UPDATE_USER = FrmPopUp.gUPDATE_USER
   s_UPDATE_DATETIME = FrmPopUp.gUPDATE_DATETIME
   Unload FrmPopUp
   Me.MousePointer = 11
   Screen.MousePointer = 11
   Call bSetUI(mScreenMasterMode.Mode)
   txtDoc_No.Text = s_DOC_NO
   txtDoc_No.tag = s_DISPOSAL_ID
   If Not LoadData(errcode, "S", s_DISPOSAL_ID, blnNotEditData) Then GoTo BEFORE_EXIT
   Call Chk_Enable_Master(errcode)
   If errcode <> RET_DATA_NOT_FOUND Then
      Call FillData
      txtYear.Text = s_BUDGET_YEAR
      MskDate(0).Text = s_DOC_DATE
      txtDoc_No.tag = s_DISPOSAL_ID
      txtCreate_User.Text = s_CREATE_USER
      txtCreate_DateTime.Text = s_CREATE_DATETIME
      txtUpdate_User.Text = s_UPDATE_USER
      txtUpdate_DateTime.Text = s_UPDATE_DATETIME
   End If
   Call CheckNotEditData(blnNotEditData)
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


Private Function Validate_Master() As Boolean
On Error GoTo ErrHandle
Dim sTempDate1 As String
Dim sTempDate2 As String
Validate_Master = False

If Trim$(txtDoc_No.Text) = "" Then
   Call GetResMsg(0, GetMsg(Missing_Data, "เลขที่บันทึก"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   If txtDoc_No.enabled Then txtDoc_No.SetFocus
   GoTo BEFORE_EXIT
End If

'If Trim$(txtYear.Text) = "" Then
'   Call GetResMsg(0, GetMsg(Missing_Data, "ประจำปีงบประมาณ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'   mLock.UnlockUI
'   txtYear.SetFocus
'   GoTo BEFORE_EXIT
'Else
'   If Not IsNumeric(txtYear.Text) Or Len(txtYear.Text) <> 4 Or val(txtYear.Text) < 2500 Then
'        Call GetResMsg(0, GetMsg(Invalid_Data, "ประจำปีงบประมาณ", " [YYYY]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'        mLock.UnlockUI
'        txtYear.SetFocus
'        GoTo BEFORE_EXIT
'   End If
'End If

If Not Validate_Year(txtYear, True) Then
   mLock.UnlockUI
   txtYear.SetFocus
   GoTo BEFORE_EXIT
End If

If MskDate(0).Text = gConstMskDate Then
   Call GetResMsg(0, GetMsg(Missing_Data, "วันที่บันทึก"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   If MskDate(0).enabled Then MskDate(0).SetFocus
   GoTo BEFORE_EXIT
Else
   If Not Validate_Date_MaskEd(MskDate(0), "วันที่บันทึก", True) Then
      mLock.UnlockUI
      If MskDate(0).enabled Then MskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
      If Not Validate_Date_InBudgetYear(MskDate(0), txtYear.Text) Then
         mLock.UnlockUI
         If MskDate(0).enabled Then MskDate(0).SetFocus
         GoTo BEFORE_EXIT
      End If
End If

If Not ValidateDisPosalMethod Then GoTo BEFORE_EXIT

If MskDate(2).Text = gConstMskDate Then
   Call GetResMsg(0, GetMsg(Missing_Data, "วันที่จำหน่าย"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   If MskDate(2).enabled Then MskDate(2).SetFocus
   GoTo BEFORE_EXIT
Else
   If Not Validate_Date(MskDate(2).Text, True, , "วันที่จำหน่าย", , False) Then
      mLock.UnlockUI
      If MskDate(2).enabled Then MskDate(2).SetFocus
      GoTo BEFORE_EXIT
   End If
      If Not Validate_Date_InBudgetYear(MskDate(2), txtYear.Text) Then
         mLock.UnlockUI
         If MskDate(2).enabled Then MskDate(2).SetFocus
         GoTo BEFORE_EXIT
      End If
End If

If Trim$(txtP126_Doc_No.Text) = "" Then
   Call GetResMsg(0, GetMsg(Missing_Data, "เลขที่ พ.1-26"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   If txtP126_Doc_No.enabled Then txtP126_Doc_No.SetFocus
   GoTo BEFORE_EXIT
End If

If MskDate(1).Text = gConstMskDate Then
   Call GetResMsg(0, GetMsg(Missing_Data, "วันที่ พ.1-26"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   If MskDate(1).enabled Then MskDate(1).SetFocus
   GoTo BEFORE_EXIT
Else
   If Not Validate_Date_MaskEd(MskDate(1), "วันที่ พ.1-26", False) Then
      mLock.UnlockUI
      If MskDate(1).enabled Then MskDate(1).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date_InBudgetYear(MskDate(1), txtYear.Text) Then
      mLock.UnlockUI
      If MskDate(1).enabled Then MskDate(1).SetFocus
      GoTo BEFORE_EXIT
   End If
End If

      sTempDate1 = DateDMY2YMD(MskDate(1).Text)
      sTempDate1 = Replace(sTempDate1, "-", "")
      
      sTempDate2 = DateDMY2YMD(MskDate(2).Text)
      sTempDate2 = Replace(sTempDate2, "-", "")
      
      If val(sTempDate2) < val(sTempDate1) Then
         Call GetResMsg(0, "วันที่จำหน่ายต้องไม่น้อยกว่าวันที่ พ.1-26", , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If MskDate(2).enabled Then MskDate(2).SetFocus
         GoTo BEFORE_EXIT
      End If
      
If Not CheckDataInGrid Then GoTo BEFORE_EXIT

Validate_Master = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Master")
   Err.Raise gErrhandler.LastErrNo, "Validate_Master", gErrhandler.LastErrMsg
End Function

Private Function ValidateDisMethodIDinGrid() As Boolean
On Error GoTo ErrHandle

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateDisMethodIDinGrid")
   Err.Raise gErrhandler.LastErrNo, "ValidateDisMethodIDinGrid", gErrhandler.LastErrMsg
End Function


Private Function CheckDataInGrid() As Boolean
On Error GoTo ErrHandle
Dim i As Long

CheckDataInGrid = False

If mCArray.ItemCount < 1 Then
   Call GetResMsg(0, GetMsg(Require_Data_InGrid, "รายละเอียดเครื่องจักรกล"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   If grdEX.Visible And grdEX.enabled Then grdEX.SetFocus
   GoTo BEFORE_EXIT
End If

CheckDataInGrid = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckDataInGrid")
   Err.Raise gErrhandler.LastErrNo, "CheckDataInGrid", gErrhandler.LastErrMsg
End Function


Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Dim sDocNo As String
Dim errcode As Long
Dim blnNotEditData As Boolean
If Not Validate_Master Then GoTo BEFORE_EXIT
sDocNo = Trim$(txtDoc_No.Text)
If Not CheckRentBefDisposal Then GoTo BEFORE_EXIT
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
txtDoc_No.Text = sDocNo
If Not LoadData(errcode, "E", sDocNo, blnNotEditData) Then GoTo BEFORE_EXIT
Call Chk_Enable_Master(errcode)
Call FillData
Call CheckNotEditData(blnNotEditData)
mLock.UnlockUI
If txtDoc_No.enabled Then txtDoc_No.SetFocus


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

   Call ShowPopUpDocNo  'หา ครั้งที่ประกาศ
   mLock.UnlockUI
   If txtDoc_No.enabled Then txtDoc_No.SetFocus
   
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


   If Not mLock Is Nothing Then Set mLock = Nothing
   If Not mCArray Is Nothing Then Set mCArray = Nothing
   If Not mCGridEx Is Nothing Then Set mCGridEx = Nothing
   If Not frmEMSS842 Is Nothing Then Set frmEMSS842 = Nothing
    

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
   Call SETUI

   Call bSetUI(mScreenMasterMode.Mode)
   Call InitGrid
   If Not LoadData_DisPosal Then Call CHECK_ENABLED_UI(Me, False, cmdExit.name): GoTo BEFORE_EXIT

   ShapeBackGround.FillColor = COLOR_TAB_PANEL
   fra_2.BackColor = COLOR_TAB_PANEL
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
   cmdSearch.tag = gE8_CMD_SERACH
   cmdFind(0).tag = gE8_CMD_SERACH
   cmdConfirm.tag = gE8_CMD_CONFIRM
   CmdCancel_Confirm.tag = gE8_CMD_CANCEL_CONFIRM
'   Call SetTagPermission(Me, mOBJECT_CODE, True)
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ControlPermission")
   Err.Raise gErrhandler.LastErrNo, "ControlPermission", gErrhandler.LastErrMsg
End Function

Private Sub SETUI()
On Error GoTo ErrHandle

   fraMain.Top = MAIN_TOP: fraMain.Width = MAIN_WIDTH
   fraMain.Height = MAIN_HEIGHT: fraMain.left = MAIN_LEFT
   
   ShapeBackGround.Top = SHAPE_TOP: ShapeBackGround.Width = SHAPE_WIDTH
   ShapeBackGround.Height = SHAPE_HEIGHT: ShapeBackGround.left = SHAPE_LEFT
   
   fra_2.BorderStyle = 0: fra_User.BorderStyle = 0
   
   fra_2.Top = FRA_CONTROL_TOP: fra_2.Width = FRA_CONTROL_WIDTH
   fra_2.Height = FRA_CONTROL_HEIGHT: fra_2.left = FRA_CONTROL_LEFT
   
   fraButtom.Top = FBUTTOM_TOP: fraButtom.Height = FBUTTOM_HEIGHT
   fraButtom.Width = FBUTTOM_WIDTH: fraButtom.left = FBUTTOM_LEFT

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SETUI")
   Err.Raise gErrhandler.LastErrNo, "SETUI", gErrhandler.LastErrMsg
End Sub


Private Sub InitGrid()
On Error GoTo ErrHandle
Dim colNew As JSColumn

Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Call Grid_Init_Default(grdEX, False, True, True)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ครั้งที่/ปี", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 3, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อเครื่องจักรกล", 4, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุ", 4, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "DISPOSAL_D_ID", 0, jgexAlignCenter, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "DISPOSAL_ID", 0, jgexAlignLeft, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "APPROVE_ID", 0, jgexAlignCenter, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "DOH_ID", 0, jgexAlignCenter, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "JN2_ID", 0, jgexAlignCenter, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาประเมินตาม จน.2", 0, jgexAlignRight) ' ไม่ใช่
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาประเมินขั้นต่ำ", 0, jgexAlignRight) ' ไม่ใช่
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาขาย", 0, jgexAlignRight) ' ไม่ใช่

m_TotalWidth = 14
   
Call CrateGrid(grdEX, m_GXColumns, m_TotalWidth)

Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray
Call mCArray.init(CONST_COL_COUNT)
Call mCGridEx.InitObject(grdEX, mCArray, , False)
grdEX.AllowDelete = True
mCGridEx.AutoSortColumn = False
mCGridEx.NotColumnResize = True
   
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
         
         cmdAdd.Visible = True: cmdAdd.enabled = cBoolTag(cmdAdd.tag)   'True
         cmdEdit.Visible = False: cmdEdit.enabled = False
         cmdDelete.Visible = False: cmdDelete.enabled = False
         cmdSearch.Visible = True: cmdSearch.enabled = cBoolTag(cmdSearch.tag)    'True
         cmdSave.Visible = False: cmdSave.enabled = False
         cmdCancel.Visible = False: cmdCancel.enabled = False
         cmdExit.Visible = True: cmdExit.enabled = True
         cmdConfirm.Visible = False: cmdConfirm.enabled = False
         CmdCancel_Confirm.Visible = False: CmdCancel_Confirm.enabled = False
         
         For Each UI In Controls
            If TypeOf UI Is SmartTextBox Then
               If UI.name <> txtDoc_No.name Then
                  UI.Locked = True
                  UI.TabStop = False
                  UI.Text = ""
                  UI.tag = ""
               End If
            ElseIf TypeOf UI Is OptionButton Then
               UI.enabled = False
            ElseIf TypeOf UI Is ComboBox Then
               UI.enabled = False
               UI.listindex = -1
            ElseIf TypeOf UI Is MaskEdBox Then
               UI.enabled = False
               If UI.name = "MskDate" Then
                  UI.Text = gConstMskDate
               End If
            ElseIf TypeOf UI Is CommandButton Then
               If UI.name = cmdAdd.name Or UI.name = cmdSearch.name Then
                  UI.enabled = cBoolTag(UI.tag)  'True
               ElseIf UI.name = cmdExit.name Then
                  UI.enabled = True
               ElseIf UI.name = "cmdFind" Then
                  If UI.Index = 0 Then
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
                  
         cmdAdd.Visible = True: cmdAdd.enabled = False
         cmdEdit.Visible = False: cmdEdit.enabled = False
         cmdDelete.Visible = False: cmdDelete.enabled = False
         cmdSearch.Visible = False: cmdSearch.enabled = False
         cmdSave.Visible = True: cmdSave.enabled = True
         cmdCancel.Visible = True: cmdCancel.enabled = True
         cmdExit.Visible = False: cmdExit.enabled = False
         cmdConfirm.Visible = False: cmdConfirm.enabled = False
         CmdCancel_Confirm.Visible = False: CmdCancel_Confirm.enabled = False
         
         For Each UI In Controls
            If TypeOf UI Is SmartTextBox Then
               If UI.name <> txtCreate_User.name And UI.name <> txtCreate_DateTime.name And _
                  UI.name <> txtUpdate_User.name And UI.name <> txtUpdate_DateTime.name And _
                  UI.name <> txtTime_Year.name And UI.name <> txtDoh_No.name And _
                  UI.name <> txtDoh_Name.name Then
                     UI.Locked = False
                     UI.TabStop = True
                     UI.Text = ""
                     UI.tag = ""
                     UI.BackColor = COLOR_ENABLED_TEXT
               Else
                  UI.Locked = True
                  UI.TabStop = False
                  UI.Text = ""
                  UI.tag = ""
               End If
            ElseIf TypeOf UI Is OptionButton Then
               UI.enabled = True
            ElseIf TypeOf UI Is ComboBox Then
               UI.enabled = True
               UI.listindex = -1
            ElseIf TypeOf UI Is MaskEdBox Then
               UI.enabled = True
               If UI.name = "MskDate" Then
                  UI.enabled = True
                  UI.Text = gConstMskDate
               End If
            ElseIf TypeOf UI Is CommandButton Then
               If UI.name = cmdSave.name Or UI.name = cmdCancel.name Or UI.name = "cmdDate" Or UI.name = cmdAddDetail.name Then
                  UI.enabled = True
               ElseIf UI.name = "cmdFind" Then
                  UI.enabled = False
               Else
                  UI.enabled = False
               End If
            End If
         Next
         
      Case Enum_ScrMode.edit
                  
         cmdAdd.Visible = False: cmdAdd.enabled = False
         cmdEdit.Visible = True: cmdEdit.enabled = False
         cmdDelete.Visible = False: cmdDelete.enabled = False
         cmdSearch.Visible = False: cmdSearch.enabled = False
         cmdSave.Visible = True: cmdSave.enabled = True
         cmdCancel.Visible = True: cmdCancel.enabled = True
         cmdExit.Visible = False: cmdExit.enabled = False
         cmdConfirm.Visible = False: cmdConfirm.enabled = False
         CmdCancel_Confirm.Visible = False: CmdCancel_Confirm.enabled = False
         
         For Each UI In Controls
            If TypeOf UI Is SmartTextBox Then
               If UI.name <> txtCreate_User.name And UI.name <> txtCreate_DateTime.name And _
                  UI.name <> txtUpdate_User.name And UI.name <> txtUpdate_DateTime.name And _
                  UI.name <> txtTime_Year.name And UI.name <> txtDoh_No.name And _
                  UI.name <> txtDoh_Name.name And UI.name <> txtYear.name Then
                  
                     UI.Locked = False
                     UI.TabStop = True

               Else
                  UI.Locked = True
                  UI.TabStop = False
                  UI.BackColor = COLOR_DISABLED_TEXT
               End If
            ElseIf TypeOf UI Is OptionButton Then
               UI.enabled = True
            ElseIf TypeOf UI Is ComboBox Then
               UI.enabled = True
            ElseIf TypeOf UI Is MaskEdBox Then
               UI.enabled = True
               If UI.name = "MskDate" Then
                  UI.enabled = True
               End If
            ElseIf TypeOf UI Is CommandButton Then
               If UI.name = cmdSave.name Or UI.name = cmdCancel.name Or UI.name = "cmdDate" Or UI.name = cmdAddDetail.name Then
                  UI.enabled = True
               ElseIf UI.name = "cmdFind" Then
                  If UI.Index = 1 Then
                     UI.enabled = True
                  Else
                     UI.enabled = False
                  End If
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


Private Sub txtDoc_No_Change()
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
   Call gErrhandler.LogError(MODULE_NAME, "txtDoc_No_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDoc_No_GotFocus()
On Error GoTo ErrHandle


Call SetHighLightTextBox(txtDoc_No)


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDoc_No_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub CheckNotEditData(ByVal blnEditData As Boolean)
On Error GoTo ErrHandle

If blnEditData Then
   'Call GetResMsg(0, "เครื่องจักรกลถูกจำหน่ายเรียบร้อยแล้ว ไม่สามารถแก้ไขข้อมูลได้", , vbInformation, MSG_TITLE_INFORMATION)
   cmdAdd.enabled = cBoolTag(cmdAdd.tag)    'True
   cmdEdit.enabled = False
   cmdDelete.enabled = False
   cmdExit.enabled = True
   cmdConfirm.enabled = False
   CmdCancel_Confirm.enabled = cBoolTag(CmdCancel_Confirm.tag)     'True
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckNotEditData")
   Err.Raise gErrhandler.LastErrNo, "CheckNotEditData", gErrhandler.LastErrMsg
End Sub

Private Sub txtDoc_No_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim blnNotEditData As Boolean
Dim sCode As String
Dim errcode As Long

If KeyCode = vbKeyReturn Then
   If mScreenMasterMode.Mode = Initial Then
      If Trim$(txtDoc_No.Text) = "" Then
         'SendKeys "{TAB}"
      Else
         If Not (cmdSearch.enabled Or cBoolTag(cmdSearch.tag)) Then
            Call ShowMsgbox_NoPermission(TITLE_NAME)
            GoTo BEFORE_EXIT
         End If
         Call bSetUI(mScreenMasterMode.Mode)
         sCode = Trim$(txtDoc_No.Text)
         If Not LoadData(errcode, "E", sCode, blnNotEditData) Then GoTo BEFORE_EXIT
            Call Chk_Enable_Master(errcode)
            If errcode <> RET_DATA_NOT_FOUND Then
               Call FillData
            End If
         Call CheckNotEditData(blnNotEditData)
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
   Call gErrhandler.LogError(MODULE_NAME, "txtDoc_No_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtgridRemark_GotFocus()
On Error GoTo ErrHandle


Call SetHighLightTextBox(txtgridRemark)


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtgridRemark_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtP126_Doc_No_GotFocus()
On Error GoTo ErrHandle


Call SetHighLightTextBox(txtP126_Doc_No)


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtP126_Doc_No_GotFocus")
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
   Call gErrhandler.LogError(MODULE_NAME, "txtReMark_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function Insert_ToDB() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim i As Long, lngRowCount As Long
Dim mServiceName As String
Dim in_Org_ID As String, in_BUDGET_EQUIP_TYPE As String
Dim in_DISPOSAL_METHOD_ID As String, in_DOC_NO As String
Dim in_DOC_DATE As String, in_BUDGET_YEAR As String
Dim in_P126_DOC_NO As String, in_P126_DOC_DATE As String
Dim in_BIDDER_NAME As String, in_BIDDER_CARD_ID As String
Dim in_BIDDER_COMPANY As String, in_BIDDER_COMP_NO As String
Dim in_REMARK As String, in_TOTAL_PRICE As String
Dim in_COMMITTEE_MIN1 As String, in_COMMITTEE_MIN2 As String
Dim in_COMMITTEE_MIN3 As String, in_COMMITTEE_SALES1 As String
Dim in_COMMITTEE_SALES2 As String, in_COMMITTEE_SALES3 As String
Dim in_RESULT_DOC_NO As String, in_RESULT_DOC_DATE As String
Dim in_USER_NAME As String, in_DISPOSAL_DATE As String
Dim in_APPROVE_ID As String, in_DOH_ID As String
Dim in_JN2_ID As String, in_PRICE_MIN As String
Dim in_PRICE_SALES As String, in_REMARK_D As String
Dim sDetailThai As String
Insert_ToDB = False



in_Org_ID = gUser.ORG_ID
in_BUDGET_EQUIP_TYPE = gCurrBudgetEquipType
in_DISPOSAL_METHOD_ID = Trim$(mArDisPosal(cboDis.listindex).DISPOSAL_METHOD_ID)
in_DOC_NO = Trim$(txtDoc_No.Text)
in_DOC_DATE = DateDMY2YMD(MskDate(0).Text)
in_BUDGET_YEAR = Trim$(txtYear.Text)
in_P126_DOC_NO = Trim$(txtP126_Doc_No.Text)
in_REMARK = Trim$(txtRemark.Text)
in_TOTAL_PRICE = "0.00"
in_DISPOSAL_DATE = DateDMY2YMD(MskDate(2).Text)
If MskDate(1).Text <> gConstMskDate Then
   in_P126_DOC_DATE = DateDMY2YMD(MskDate(1).Text)
End If

pSASD = gSaSc.SASDAlloc
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", in_Org_ID) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", in_BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "DISPOSAL_METHOD_ID", in_DISPOSAL_METHOD_ID) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", in_DOC_NO) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE", in_DOC_DATE) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", in_BUDGET_YEAR) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "DISPOSAL_DATE", in_DISPOSAL_DATE) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "P126_DOC_NO", in_P126_DOC_NO) Then GoTo BEFORE_EXIT
If Trim$(in_P126_DOC_DATE) <> "" Then
   If Not SASDAddVar(gSaSc, pSASD, "P126_DOC_DATE", in_P126_DOC_DATE) Then GoTo BEFORE_EXIT
End If
If Not SASDAddVar(gSaSc, pSASD, "REMARK", in_REMARK) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "TOTAL_PRICE", in_TOTAL_PRICE) Then GoTo BEFORE_EXIT
'If Not SASDAddVar(gSASc, pSASD, "BIDDER_NAME", in_BIDDER_NAME) Then GoTo BEFORE_EXIT
'If Not SASDAddVar(gSASc, pSASD, "BIDDER_CARD_ID", in_BIDDER_CARD_ID) Then GoTo BEFORE_EXIT
'If Not SASDAddVar(gSASc, pSASD, "BIDDER_COMPANY", in_BIDDER_COMPANY) Then GoTo BEFORE_EXIT
'If Not SASDAddVar(gSASc, pSASD, "BIDDER_COMP_NO", in_BIDDER_COMP_NO) Then GoTo BEFORE_EXIT
'If Not SASDAddVar(gSASc, pSASD, "COMMITTEE_MIN1", in_COMMITTEE_MIN1) Then GoTo BEFORE_EXIT
'If Not SASDAddVar(gSASc, pSASD, "COMMITTEE_MIN2", in_COMMITTEE_MIN2) Then GoTo BEFORE_EXIT
'If Not SASDAddVar(gSASc, pSASD, "COMMITTEE_MIN3", in_COMMITTEE_MIN3) Then GoTo BEFORE_EXIT
'If Not SASDAddVar(gSASc, pSASD, "COMMITTEE_SALES1", in_COMMITTEE_SALES1) Then GoTo BEFORE_EXIT
'If Not SASDAddVar(gSASc, pSASD, "COMMITTEE_SALES2", in_COMMITTEE_SALES2) Then GoTo BEFORE_EXIT
'If Not SASDAddVar(gSASc, pSASD, "COMMITTEE_SALES3", in_COMMITTEE_SALES3) Then GoTo BEFORE_EXIT
'If Not SASDAddVar(gSASc, pSASD, "RESULT_DOC_NO", in_RESULT_DOC_NO) Then GoTo BEFORE_EXIT
'If Not SASDAddVar(gSASc, pSASD, "RESULT_DOC_DATE", in_RESULT_DOC_DATE) Then GoTo BEFORE_EXIT

'ROW_COUNT

lngRowCount = 0
For i = 1 To mCArray.ItemCount
   in_APPROVE_ID = Trim$(mCArray.data(i, CONST_APPROVE_ID))
   in_DOH_ID = Trim$(mCArray.data(i, CONST_DOH_ID))
   in_JN2_ID = Trim$(mCArray.data(i, CONST_JN2_ID))
   in_PRICE_MIN = "0.00"
   in_PRICE_SALES = "0.00"
   in_REMARK = Trim$(mCArray.data(i, CONST_REMARK))
   If Not SASDAddVar_Array(gSaSc, pSASD, "APPROVE_ID", in_APPROVE_ID, lngRowCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSaSc, pSASD, "DOH_ID", in_DOH_ID, lngRowCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSaSc, pSASD, "JN2_ID", in_JN2_ID, lngRowCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSaSc, pSASD, "PRICE_MIN", in_PRICE_MIN, lngRowCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSaSc, pSASD, "PRICE_SALES", in_PRICE_SALES, lngRowCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSaSc, pSASD, "REMARK", in_REMARK, lngRowCount) Then GoTo BEFORE_EXIT
   lngRowCount = lngRowCount + 1
Next
If Not SASDAddVar(gSaSc, pSASD, "ROW_COUNT", CStr(lngRowCount)) Then GoTo BEFORE_EXIT
mServiceName = "E8_InsOtherEQDisposal"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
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

Private Function Delete_ToDB() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim in_DISPOSAL_ID As String
Dim in_P126_ID As String

Dim mServiceName As String
Delete_ToDB = False

in_DISPOSAL_ID = Trim$(txtDoc_No.tag)
in_P126_ID = Trim$(txtP126_Doc_No.tag)

pSASD = gSaSc.SASDAlloc
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "DISPOSAL_ID", in_DISPOSAL_ID) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "P126_ID", in_P126_ID) Then GoTo BEFORE_EXIT
mServiceName = "E8_DelOtherEQDisposal"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

If Not SASDShow_Return_Delete(gSaSc, rcode) Then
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
Dim sData As String, sDetailThai As String
Dim in_DISPOSAL_ID As String, in_BUDGET_EQUIP_TYPE As String
Dim in_DISPOSAL_METHOD_ID As String, in_DOC_NO As String
Dim in_DOC_DATE As String, in_BUDGET_YEAR As String
Dim in_P126_ID As String
Dim in_P126_DOC_NO As String, in_P126_DOC_DATE As String
Dim in_BIDDER_NAME As String, in_BIDDER_CARD_ID As String
Dim in_BIDDER_COMPANY As String, in_BIDDER_COMP_NO As String
Dim in_REMARK As String, in_TOTAL_PRICE As String
Dim in_COMMITTEE_MIN1 As String, in_COMMITTEE_MIN2 As String
Dim in_COMMITTEE_MIN3 As String, in_COMMITTEE_SALES1 As String
Dim in_COMMITTEE_SALES2 As String, in_COMMITTEE_SALES3 As String
Dim in_RESULT_DOC_NO As String, in_RESULT_DOC_DATE As String
Dim in_USER_NAME As String, in_DISPOSAL_DATE As String
Dim in_APPROVE_ID As String, in_DOH_ID As String
Dim in_JN2_ID As String, in_PRICE_MIN As String
Dim in_PRICE_SALES As String, in_REMARK_D As String
Dim i As Long, lngRowCount As Long
Dim mServiceName As String
Update_ToDB = False

in_DISPOSAL_ID = Trim$(txtDoc_No.tag)
in_DISPOSAL_METHOD_ID = Trim$(mArDisPosal(cboDis.listindex).DISPOSAL_METHOD_ID)
in_DOC_NO = Trim$(txtDoc_No.Text)
in_DOC_DATE = DateDMY2YMD(MskDate(0).Text)
in_BUDGET_YEAR = Trim$(txtYear.Text)
in_P126_ID = txtP126_Doc_No.tag
in_P126_DOC_NO = Trim$(txtP126_Doc_No.Text)
in_REMARK = Trim$(txtRemark.Text)
in_TOTAL_PRICE = "0.00"
in_DISPOSAL_DATE = DateDMY2YMD(MskDate(2).Text)
If MskDate(1).Text <> gConstMskDate Then
   in_P126_DOC_DATE = DateDMY2YMD(MskDate(1).Text)
End If


pSASD = gSaSc.SASDAlloc
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "DISPOSAL_ID", in_DISPOSAL_ID) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", in_BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "DISPOSAL_METHOD_ID", in_DISPOSAL_METHOD_ID) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", in_DOC_NO) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE", in_DOC_DATE) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", in_BUDGET_YEAR) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "DISPOSAL_DATE", in_DISPOSAL_DATE) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "P126_ID", in_P126_ID) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "P126_DOC_NO", in_P126_DOC_NO) Then GoTo BEFORE_EXIT
If MskDate(1).Text <> gConstMskDate Then
   If Not SASDAddVar(gSaSc, pSASD, "P126_DOC_DATE", in_P126_DOC_DATE) Then GoTo BEFORE_EXIT
End If
If Not SASDAddVar(gSaSc, pSASD, "REMARK", in_REMARK) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "TOTAL_PRICE", in_TOTAL_PRICE) Then GoTo BEFORE_EXIT
'If Not SASDAddVar(gSASc, pSASD, "BIDDER_NAME", in_BIDDER_NAME) Then GoTo BEFORE_EXIT
'If Not SASDAddVar(gSASc, pSASD, "BIDDER_CARD_ID", in_BIDDER_CARD_ID) Then GoTo BEFORE_EXIT
'If Not SASDAddVar(gSASc, pSASD, "BIDDER_COMPANY", in_BIDDER_COMPANY) Then GoTo BEFORE_EXIT
'If Not SASDAddVar(gSASc, pSASD, "BIDDER_COMP_NO", in_BIDDER_COMP_NO) Then GoTo BEFORE_EXIT
'If Not SASDAddVar(gSASc, pSASD, "COMMITTEE_MIN1", in_COMMITTEE_MIN1) Then GoTo BEFORE_EXIT
'If Not SASDAddVar(gSASc, pSASD, "COMMITTEE_MIN2", in_COMMITTEE_MIN2) Then GoTo BEFORE_EXIT
'If Not SASDAddVar(gSASc, pSASD, "COMMITTEE_MIN3", in_COMMITTEE_MIN3) Then GoTo BEFORE_EXIT
'If Not SASDAddVar(gSASc, pSASD, "COMMITTEE_SALES1", in_COMMITTEE_SALES1) Then GoTo BEFORE_EXIT
'If Not SASDAddVar(gSASc, pSASD, "COMMITTEE_SALES2", in_COMMITTEE_SALES2) Then GoTo BEFORE_EXIT
'If Not SASDAddVar(gSASc, pSASD, "COMMITTEE_SALES3", in_COMMITTEE_SALES3) Then GoTo BEFORE_EXIT
'If Not SASDAddVar(gSASc, pSASD, "RESULT_DOC_NO", in_RESULT_DOC_NO) Then GoTo BEFORE_EXIT
'If Not SASDAddVar(gSASc, pSASD, "RESULT_DOC_DATE", in_RESULT_DOC_DATE) Then GoTo BEFORE_EXIT

'ROW_COUNT

lngRowCount = 0
For i = 1 To mCArray.ItemCount
   in_APPROVE_ID = Trim$(mCArray.data(i, CONST_APPROVE_ID))
   in_DOH_ID = Trim$(mCArray.data(i, CONST_DOH_ID))
   in_JN2_ID = Trim$(mCArray.data(i, CONST_JN2_ID))
   in_PRICE_MIN = "0.00"
   in_PRICE_SALES = "0.00"
   in_REMARK = Trim$(mCArray.data(i, CONST_REMARK))
   If Not SASDAddVar_Array(gSaSc, pSASD, "APPROVE_ID", in_APPROVE_ID, lngRowCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSaSc, pSASD, "DOH_ID", in_DOH_ID, lngRowCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSaSc, pSASD, "JN2_ID", in_JN2_ID, lngRowCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSaSc, pSASD, "PRICE_MIN", in_PRICE_MIN, lngRowCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSaSc, pSASD, "PRICE_SALES", in_PRICE_SALES, lngRowCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar_Array(gSaSc, pSASD, "REMARK", in_REMARK, lngRowCount) Then GoTo BEFORE_EXIT
   lngRowCount = lngRowCount + 1
Next
If Not SASDAddVar(gSaSc, pSASD, "ROW_COUNT", CStr(lngRowCount)) Then GoTo BEFORE_EXIT
mServiceName = "E8_UpdOtherEQDisposal"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

If Not SASDShow_Return_Update(gSaSc, rcode) Then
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

Private Function LoadData(ByRef errcode As Long, ByVal sServiceType As String, ByVal sCode As String, ByRef blnNotEdit As Boolean) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sTemp As String
Dim sData As String
Dim pData() As String
Dim sFlag As String, sMskDate As String
Dim sUsrCreate As String, sUsrCreateDate As String
Dim sUsrUpdate As String, sUsrUpdateDate As String
Dim mServiceName As String
Dim sMethodID As String, sMethodName As String
Dim sEQ_STATUS As String, sDISPOSAL_DATE As String
Dim sDOC_STATUS As String
Dim i As Long
LoadData = False
mCArray.Clear


pSASD = gSaSc.SASDAlloc
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", sServiceType) Then GoTo BEFORE_EXIT

If sServiceType = "S" Then
   If Not SASDAddVar(gSaSc, pSASD, "DISPOSAL_ID", sCode) Then GoTo BEFORE_EXIT
Else
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", sCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DISPOSAL_METHOD_ID", "0") Then GoTo BEFORE_EXIT
End If
mServiceName = "E8_GetOtherEQDisposal"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
If rcode <= 0 Then
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, RET_CODE)
If val(sData) = RET_DATA_NOT_FOUND Then
   mCGridEx.Rebind
   LoadData = True
   errcode = RET_DATA_NOT_FOUND
   Call GetResMsg(0, GetMsg(No_Data_Found, "เลขที่ประกาศ"), , vbInformation, MSG_TITLE_INFORMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, RET_MSG)
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

sDOC_STATUS = SASDGetValue(gSaSc, rcode, "DOC_STATUS")
If sDOC_STATUS = "Y" Then
   blnNotEdit = True
End If

sMethodID = SASDGetValue(gSaSc, rcode, "DISPOSAL_METHOD_ID")
sMethodName = SASDGetValue(gSaSc, rcode, "DISPOSAL_METHOD_NAME")
Call SetMethod(sMethodID, sMethodName)
txtDoc_No.Text = SASDGetValue(gSaSc, rcode, "DOC_NO")
sTemp = SASDGetValue(gSaSc, rcode, "DISPOSAL_ID")
txtDoc_No.tag = SASDGetValue(gSaSc, rcode, "DISPOSAL_ID")
txtYear.Text = SASDGetValue(gSaSc, rcode, "BUDGET_YEAR")
sMskDate = SASDGetValue(gSaSc, rcode, "DOC_DATE")
If sMskDate <> "" Then
   MskDate(0).Text = ThaiDate(sMskDate, True)
Else
   MskDate(0).Text = gConstMskDate
End If

sMskDate = SASDGetValue(gSaSc, rcode, "DISPOSAL_DATE")
If sMskDate <> "" Then
   MskDate(2).Text = ThaiDate(sMskDate, True)
Else
   MskDate(2).Text = gConstMskDate
End If

txtP126_Doc_No.tag = SASDGetValue(gSaSc, rcode, "P126_ID")

txtP126_Doc_No.Text = SASDGetValue(gSaSc, rcode, "P126_DOC_NO")
sMskDate = SASDGetValue(gSaSc, rcode, "P126_DOC_DATE")
If sMskDate <> "" Then
   MskDate(1).Text = ThaiDate(sMskDate, True)
Else
   MskDate(1).Text = gConstMskDate
End If
txtRemark.Text = SASDGetValue(gSaSc, rcode, "REMARK")

sUsrCreate = SASDGetValue(gSaSc, rcode, "CREATE_USER")
sUsrCreateDate = SASDGetValue(gSaSc, rcode, "CREATE_DATETIME")
sUsrUpdate = SASDGetValue(gSaSc, rcode, "UPDATE_USER")
sUsrUpdateDate = SASDGetValue(gSaSc, rcode, "UPDATE_DATETIME")

txtCreate_User.Text = sUsrCreate
txtCreate_DateTime.Text = ThaiDate(sUsrCreateDate)
txtUpdate_User.Text = sUsrUpdate
txtUpdate_DateTime.Text = ThaiDate(sUsrUpdateDate)

sData = gSaSc.SASDGetValue(rcode, ROW_COUNT)
Rowcount = val(sData)
ReDim pData(CONST_COL_COUNT - 1) As String


For i = 0 To Rowcount - 1

   If i = 0 Then
      sEQ_STATUS = SASDGetValue_Array(gSaSc, rcode, "EQ_STATUS", i)
      sDISPOSAL_DATE = SASDGetValue_Array(gSaSc, rcode, "DISPOSAL_DATE", i)
      If Trim$(sEQ_STATUS) = gEqStatus.Disposal And Trim$(sDISPOSAL_DATE) <> "" Then ' E
         blnNotEdit = True
      End If
   End If

   pData(CONST_NO) = i + 1
   pData(CONST_DISPOSAL_D_ID) = SASDGetValue_Array(gSaSc, rcode, "DISPOSAL_D_ID", i)
   pData(CONST_DISPOSAL_ID) = SASDGetValue_Array(gSaSc, rcode, "DISPOSAL_ID", i)
   pData(CONST_APPROVE_ID) = SASDGetValue_Array(gSaSc, rcode, "APPROVE_ID", i)
   pData(CONST_TIMES_YEAR) = SASDGetValue_Array(gSaSc, rcode, "TIMES_YEAR", i)
   pData(CONST_DOH_ID) = SASDGetValue_Array(gSaSc, rcode, "DOH_ID", i)
   pData(CONST_DOH_NO) = SASDGetValue_Array(gSaSc, rcode, "DOH_NO", i)
   pData(CONST_DOH_NAME) = SASDGetValue_Array(gSaSc, rcode, "DOH_NAME", i)
   pData(CONST_JN2_ID) = SASDGetValue_Array(gSaSc, rcode, "JN2_ID", i)
   pData(CONST_ESTIMATE_VALUE) = Format_Number(SASDGetValue_Array(gSaSc, rcode, "ESTIMATE_VALUE", i), 2, True)
   pData(CONST_PRICE_MIN) = Format_Number(SASDGetValue_Array(gSaSc, rcode, "PRICE_MIN", i), 2, True)
   pData(CONST_PRICE_SALES) = Format_Number(SASDGetValue_Array(gSaSc, rcode, "PRICE_SALES", i), 2, True)
   pData(CONST_REMARK) = SASDGetValue_Array(gSaSc, rcode, "REMARK", i)
   pData(CONST_DOH_NO) = Format_Machine(pData(CONST_DOH_NO))
   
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

Private Sub SetMethod(ByVal sMethodID As String, ByVal sMethodName As String)
On Error GoTo ErrHandle
Dim i As Long

   For i = 0 To UBound(mArDisPosal)
      If Trim$(mArDisPosal(i).DISPOSAL_METHOD_ID) = Trim$(sMethodID) Then
         cboDis.listindex = i
         Exit Sub
      End If
   Next
   cboDis.Text = sMethodName

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetMethod")
   Err.Raise gErrhandler.LastErrNo, "SetMethod", gErrhandler.LastErrMsg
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

Private Function LoadData_DisPosal() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim mServiceName As String, sName As String
Dim pData() As String
Dim blnFlag As Boolean  ' check ดูว่า มี record status Y
Dim i As Long
LoadData_DisPosal = False
blnFlag = False
cboDis.Clear
sName = "วิธีจำหน่าย"
pSASD = gSaSc.SASDAlloc
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
mServiceName = "E8_LstDisposalMethod"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
If rcode <= 0 Then
   Call GetResMsg(0, "ไม่สามารถแสดงข้อมูล" & vbNewLine & sName & "ได้", mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, RET_CODE)
If val(sData) = RET_DATA_NOT_FOUND Then
   mCGridEx.Rebind
   Call GetResMsg(0, GetMsg(No_Data_Found, sName), , vbInformation, MSG_TITLE_INFORMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(0, "ไม่สามารถแสดงข้อมูล" & vbNewLine & sName & "ได้", sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, ROW_COUNT)
Rowcount = val(sData)

ReDim pData(2) As String
ReDim mArDisPosal(0) As TypeDisPosal

For i = 0 To Rowcount - 1

   pData(0) = gSaSc.SASDGetValue(rcode, "DISPOSAL_METHOD_ID" & "[" & i & "]")
   pData(2) = gSaSc.SASDGetValue(rcode, "STATUS" & "[" & i & "]")
   
   If Trim$(pData(2)) = FLAG_Y And val(pData(0)) <> val(gConstDISPOSAL_METHOD_ID_1) Then
      If i <> 0 And blnFlag Then    'ไม่ใช่ Record แรก
         ReDim Preserve mArDisPosal(UBound(mArDisPosal) + 1) As TypeDisPosal
      End If
      
      pData(1) = gSaSc.SASDGetValue(rcode, "DISPOSAL_METHOD_NAME" & "[" & i & "]")
      mArDisPosal(UBound(mArDisPosal)).DISPOSAL_METHOD_ID = pData(0)
      mArDisPosal(UBound(mArDisPosal)).DISPOSAL_METHOD_NAME = pData(1)
      cboDis.AddItem mArDisPosal(UBound(mArDisPosal)).DISPOSAL_METHOD_NAME, UBound(mArDisPosal)
      blnFlag = True
   End If
   
Next

If Not blnFlag Then
   Call GetResMsg(0, "ข้อมูล" & sName & "ทั้งหมดถูกยกเลิก", , vbInformation, MSG_TITLE_INFORMATION)
   GoTo BEFORE_EXIT
End If

LoadData_DisPosal = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData_DisPosal")
   Err.Raise gErrhandler.LastErrNo, "LoadData_DisPosal", gErrhandler.LastErrMsg
End Function

Private Function ConfirmToDB(ByVal sServiceOpt As String, ByVal sMsg As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim i As Long, lngCount As Long
Dim in_DISPOSAL_ID As String
Dim in_P126_ID As String
Dim in_DOC_DATE As String, in_DISPOSAL_DATE As String, in_P126_DOC_DATE As String
Dim sData As String
Dim sThaiDetail As String
Dim mServiceName As String

ConfirmToDB = False
sMsg = "ไม่สามารถปรับปรุงทะเบียนได้"
in_DISPOSAL_ID = Trim$(txtDoc_No.tag)
in_P126_ID = Trim$(txtP126_Doc_No.tag)

in_DOC_DATE = DateDMY2YMD(MskDate(0).Text)
in_DISPOSAL_DATE = DateDMY2YMD(MskDate(2).Text)
in_P126_DOC_DATE = DateDMY2YMD(MskDate(1).Text)

pSASD = gSaSc.SASDAlloc
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", sServiceOpt) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "DISPOSAL_ID", in_DISPOSAL_ID) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "P126_ID", in_P126_ID) Then GoTo BEFORE_EXIT

If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE", in_DOC_DATE) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "DISPOSAL_DATE", in_DISPOSAL_DATE) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "P126_DOC_DATE", in_P126_DOC_DATE) Then GoTo BEFORE_EXIT

mServiceName = "E8_ConfEquipStatus"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
If rcode <= 0 Then
   Call GetResMsg(0, sMsg, mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, "RET_CODE")

If val(sData) = RET_DATA_NOT_FOUND Then
   sThaiDetail = gSaSc.SASDGetValue(rcode, RET_MSG_TH)
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(0, sMsg, sData, vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) = RET_DUPLICATE_DATA Then '/* เครื่องจักรกลไม่อยู่ในสถานะอนุมัติจำหน่าย */
   sThaiDetail = gSaSc.SASDGetValue(rcode, RET_MSG_TH)
   If Trim$(sThaiDetail) <> "" Then
      sMsg = sMsg & "เนื่องจาก " & vbNewLine & "เครื่องจักรกล " & Format_Machine(sThaiDetail, True)
      sMsg = sMsg & " ไม่อยู่ในสถานะอนุมัติแทงจำหน่าย"
   End If
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(0, sMsg, sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
ElseIf val(sData) = RET_INVALID_PRECONDITION Then
   sThaiDetail = gSaSc.SASDGetValue(rcode, RET_MSG_TH)
   If Trim$(sThaiDetail) <> "" Then
      sMsg = sMsg & "เนื่องจาก " & sThaiDetail
   End If
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(0, sMsg, sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sThaiDetail = gSaSc.SASDGetValue(rcode, RET_MSG_TH)
   If Trim$(sThaiDetail) <> "" Then
      sMsg = sThaiDetail
   End If
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(0, sMsg, sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

ConfirmToDB = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "ConfirmToDB")
   Err.Raise gErrhandler.LastErrNo, "ConfirmToDB", gErrhandler.LastErrMsg
End Function

Private Function CheckRentBefDisposal() As Boolean
   On Error GoTo ErrHandle
   Dim sDOH_ID_ALL As String
   Dim sData As String
   Dim ListMsg As String
   Dim pSASD As Long
   Dim rcode As Long
   Dim i As Long
   Dim Rowcount As Long
   Dim out_DOH_NO As String
   Dim out_DOC_NO As String
   Dim tmp_DOH_NO As String
   Dim tmp_DOC_NO As String
   Dim lng_DOH_NO As Long
   Dim lng_DOC_NO As Long
   Dim blnEOF As Boolean
   CheckRentBefDisposal = False

   sDOH_ID_ALL = ""
   For i = 1 To mCArray.ItemCount
      sData = Trim$(mCArray.data(i, CONST_DOH_ID))
         If i <= mCArray.ItemCount Then
            If i = 1 Then
               sDOH_ID_ALL = sData
            Else
               sDOH_ID_ALL = sData & "," & sDOH_ID_ALL
            End If
         End If
   Next i

      pSASD = gSaSc.SASDAlloc
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "DOH_ALL", sDOH_ID_ALL) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
      If Not modUtil.CallService(gSaSc, "E8_CheckRentBefDisposal", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
      out_DOH_NO = SASDGetValue(gSaSc, rcode, "DOH_NO")
      out_DOC_NO = SASDGetValue(gSaSc, rcode, "DOC_NO")
      Rowcount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))
      lng_DOH_NO = 1
      lng_DOC_NO = 1
      ListMsg = ""
      If Rowcount > 0 Then
         ListMsg = "มีรายการเครื่องจักรกลอยู่ระหว่างสัญญาเช่า จำนวน " & Rowcount & " รายการ ดำเนินการต่อหรือไม่ ?"
      End If
      For i = 1 To Rowcount
         tmp_DOH_NO = Trim$(GetParam(out_DOH_NO, lng_DOH_NO, blnEOF))
         tmp_DOC_NO = Trim$(GetParam(out_DOC_NO, lng_DOC_NO, blnEOF))
         If tmp_DOH_NO <> "" And tmp_DOC_NO <> "" Then
            ListMsg = ListMsg & vbCrLf & Format_Machine(tmp_DOH_NO) & " สัญญาเช่าเลขที่ " & tmp_DOC_NO
         End If
      Next i
      If ListMsg <> "" Then
         If MsgBox(ListMsg, vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then GoTo BEFORE_EXIT
      End If
      CheckRentBefDisposal = True
      
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckRentBefDisposal")
   Err.Raise gErrhandler.LastErrNo, "CheckRentBefDisposal", gErrhandler.LastErrMsg
End Function

