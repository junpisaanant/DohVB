VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmEMSSD07 
   Appearance      =   0  'Flat
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   8655
   ClientLeft      =   -1140
   ClientTop       =   2160
   ClientWidth     =   12240
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   8655
   ScaleWidth      =   12240
   ShowInTaskbar   =   0   'False
   Begin VB.Frame fraButtons 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "Frame4"
      Height          =   1350
      Left            =   30
      TabIndex        =   96
      Top             =   6720
      Width           =   11655
      Begin VB.CommandButton cmdCancelP126 
         Caption         =   "ยกเลิก พ.1-26"
         Height          =   375
         Left            =   8760
         TabIndex        =   88
         Top             =   0
         Width           =   1400
      End
      Begin VB.CommandButton cmdApprOffEqStatus 
         Caption         =   "ยืนยันการรับของ"
         Height          =   375
         Left            =   5550
         TabIndex        =   86
         Top             =   0
         Width           =   1815
      End
      Begin VB.CommandButton cmdAdd 
         Caption         =   "เพิ่ม"
         Height          =   375
         Left            =   0
         TabIndex        =   81
         Top             =   0
         Width           =   1065
      End
      Begin VB.CommandButton cmdPrint 
         Caption         =   "พิมพ์"
         Height          =   375
         Left            =   4440
         TabIndex        =   85
         Top             =   0
         Visible         =   0   'False
         Width           =   1065
      End
      Begin VB.CommandButton cmdEdit 
         Caption         =   "แก้ไข"
         Height          =   375
         Left            =   1110
         TabIndex        =   82
         Top             =   0
         Width           =   1065
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "ลบ"
         Height          =   375
         Left            =   2220
         TabIndex        =   83
         Top             =   0
         Width           =   1065
      End
      Begin VB.CommandButton cmdSave 
         Caption         =   "บันทึก"
         Height          =   375
         Left            =   9450
         TabIndex        =   93
         Top             =   870
         Width           =   1065
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   375
         Left            =   3330
         TabIndex        =   84
         Top             =   0
         Width           =   1065
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ยกเลิก"
         Height          =   375
         Left            =   10530
         TabIndex        =   94
         Top             =   870
         Width           =   1065
      End
      Begin VB.CommandButton cmdCancelOffEqStatus 
         Caption         =   "ยกเลิกยืนยันการรับของ"
         Height          =   375
         Left            =   5550
         TabIndex        =   90
         Top             =   420
         Width           =   1815
      End
      Begin VB.CommandButton cmdSendACC 
         Caption         =   "ส่งการเงิน"
         Height          =   375
         Left            =   7400
         TabIndex        =   87
         Top             =   0
         Width           =   1350
      End
      Begin VB.CommandButton cmdCancelSendACC 
         Caption         =   "ยกเลิกส่งการเงิน"
         Height          =   375
         Left            =   7400
         TabIndex        =   91
         Top             =   420
         Width           =   1350
      End
      Begin VB.CommandButton cmdNotCancelP126 
         Caption         =   "ไม่ยกเลิก พ.1-26"
         Height          =   375
         Left            =   8760
         TabIndex        =   92
         Top             =   420
         Width           =   1400
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "ออก"
         Height          =   375
         Left            =   10530
         TabIndex        =   89
         Top             =   0
         Width           =   1065
      End
   End
   Begin VB.Frame fraMain 
      BackColor       =   &H00FFFFFF&
      Height          =   6795
      Left            =   30
      TabIndex        =   95
      Top             =   -75
      Width           =   11700
      Begin VB.Frame fraTab2_DOHDesc 
         BackColor       =   &H00F6CB8E&
         Height          =   4995
         Left            =   60
         TabIndex        =   117
         Top             =   1350
         Width           =   11580
         Begin VB.CommandButton cmdEditDetail 
            Caption         =   "แก้ไขรายการ"
            Height          =   285
            Left            =   10290
            TabIndex        =   45
            Top             =   4200
            Width           =   1185
         End
         Begin VB.CheckBox chkDeny_Flag 
            BackColor       =   &H00F6CB8E&
            Caption         =   "ผู้ซื้อไม่มารับของ"
            Height          =   345
            Left            =   6720
            TabIndex        =   40
            Top             =   3900
            Width           =   1995
         End
         Begin VB.CommandButton cmdDeleteDetail 
            Caption         =   "ลบรายการ"
            Height          =   285
            Left            =   10290
            TabIndex        =   46
            Top             =   4530
            Width           =   1185
         End
         Begin VB.CommandButton cmdAddDetail 
            Caption         =   "เพิ่มรายการ"
            Height          =   285
            Left            =   10290
            TabIndex        =   44
            Top             =   3870
            Width           =   1185
         End
         Begin VB.CheckBox chkFixPrice 
            BackColor       =   &H00F6CB8E&
            Caption         =   "กำหนดราคาขายเอง"
            Height          =   345
            Left            =   2190
            TabIndex        =   38
            Top             =   3900
            Width           =   1665
         End
         Begin GridEX20.GridEX grdData 
            Height          =   3645
            Left            =   90
            TabIndex        =   10
            Top             =   180
            Width           =   11355
            _ExtentX        =   20029
            _ExtentY        =   6429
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
            FormatStyle(1)  =   "frmEMSSD07.frx":0000
            FormatStyle(2)  =   "frmEMSSD07.frx":015C
            FormatStyle(3)  =   "frmEMSSD07.frx":020C
            FormatStyle(4)  =   "frmEMSSD07.frx":02C0
            FormatStyle(5)  =   "frmEMSSD07.frx":0398
            FormatStyle(6)  =   "frmEMSSD07.frx":0450
            ImageCount      =   0
            PrinterProperties=   "frmEMSSD07.frx":0530
         End
         Begin EMS.SmartTextBox txtPriceSale 
            Height          =   315
            Left            =   4185
            TabIndex        =   39
            Top             =   3900
            Width           =   1890
            _ExtentX        =   3334
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   2
            MaxValue        =   99999999999.99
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
         Begin VB.Label Label18 
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            ForeColor       =   &H00000000&
            Height          =   285
            Left            =   6180
            TabIndex        =   118
            Top             =   3930
            Width           =   315
         End
      End
      Begin VB.Frame fraTab1_BidWinner 
         BackColor       =   &H00F6CB8E&
         Height          =   4995
         Left            =   60
         TabIndex        =   98
         Top             =   1350
         Width           =   11580
         Begin VB.ComboBox cboProvince 
            Height          =   315
            Left            =   2715
            Style           =   2  'Dropdown List
            TabIndex        =   32
            Top             =   2550
            Width           =   2355
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   1
            Left            =   8580
            Picture         =   "frmEMSSD07.frx":0708
            Style           =   1  'Graphical
            TabIndex        =   43
            TabStop         =   0   'False
            Top             =   4140
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   3
            Left            =   8580
            Picture         =   "frmEMSSD07.frx":0E08
            Style           =   1  'Graphical
            TabIndex        =   17
            TabStop         =   0   'False
            Top             =   600
            Width           =   375
         End
         Begin EMS.SmartTextBox txtBidderCompany 
            Height          =   315
            Left            =   2715
            TabIndex        =   36
            Top             =   3360
            Width           =   6240
            _ExtentX        =   11007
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
         Begin EMS.SmartTextBox txtBidderRemark 
            Height          =   315
            Left            =   2715
            TabIndex        =   37
            Top             =   3750
            Width           =   6240
            _ExtentX        =   11007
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
         Begin EMS.SmartTextBox txtBidderName 
            Height          =   315
            Left            =   2715
            TabIndex        =   11
            Top             =   210
            Width           =   6240
            _ExtentX        =   11007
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
         Begin EMS.SmartTextBox txtBidderCompNo 
            Height          =   315
            Left            =   2715
            TabIndex        =   35
            Top             =   2970
            Width           =   2370
            _ExtentX        =   4180
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox txtTotalPrice 
            Height          =   315
            Left            =   2715
            TabIndex        =   41
            Top             =   4140
            Width           =   2370
            _ExtentX        =   4180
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
         Begin EMS.SmartTextBox txtBidderNo 
            Height          =   315
            Left            =   2715
            TabIndex        =   19
            Top             =   990
            Width           =   2370
            _ExtentX        =   4180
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
         Begin MSMask.MaskEdBox MskDate 
            Height          =   315
            Index           =   1
            Left            =   7260
            TabIndex        =   42
            Top             =   4140
            Width           =   1275
            _ExtentX        =   2249
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtBidderMoo 
            Height          =   315
            Left            =   6585
            TabIndex        =   20
            Top             =   990
            Width           =   2385
            _ExtentX        =   4207
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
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
         Begin EMS.SmartTextBox txtBidderRoad 
            Height          =   315
            Left            =   2715
            TabIndex        =   27
            Top             =   1770
            Width           =   2385
            _ExtentX        =   4207
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   60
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
         Begin EMS.SmartTextBox txtBidderTumbon 
            Height          =   315
            Left            =   6585
            TabIndex        =   28
            Top             =   1800
            Width           =   2385
            _ExtentX        =   4207
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox txtBidderAmphur 
            Height          =   315
            Left            =   2715
            TabIndex        =   29
            Top             =   2160
            Width           =   6240
            _ExtentX        =   11007
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin MSMask.MaskEdBox MskDate 
            Height          =   315
            Index           =   3
            Left            =   7260
            TabIndex        =   16
            Top             =   600
            Width           =   1275
            _ExtentX        =   2249
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtBidderSoi 
            Height          =   315
            Left            =   6585
            TabIndex        =   23
            Top             =   1380
            Width           =   2385
            _ExtentX        =   4207
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox txtBidderBuilding 
            Height          =   315
            Left            =   2715
            TabIndex        =   22
            Top             =   1380
            Width           =   2385
            _ExtentX        =   4207
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox txtBidderAddress 
            Height          =   315
            Left            =   2715
            TabIndex        =   47
            Top             =   4530
            Width           =   6240
            _ExtentX        =   11007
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
         Begin MSMask.MaskEdBox mskBidderCardID 
            Height          =   300
            Left            =   2715
            TabIndex        =   15
            Top             =   600
            Width           =   1710
            _ExtentX        =   3016
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   17
            Mask            =   "#-####-#####-##-#"
            PromptChar      =   "_"
         End
         Begin VB.Label Label13 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "จังหวัด"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   2160
            TabIndex        =   116
            Top             =   2610
            Width           =   465
         End
         Begin VB.Label Label12 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "อำเภอ/เขต"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1845
            TabIndex        =   115
            Top             =   2190
            Width           =   780
         End
         Begin VB.Label Label11 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "แขวง/ตำบล"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5700
            TabIndex        =   114
            Top             =   1800
            Width           =   825
         End
         Begin VB.Label Label10 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถนน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   2280
            TabIndex        =   113
            Top             =   1800
            Width           =   345
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หมู่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6315
            TabIndex        =   112
            Top             =   1020
            Width           =   210
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อผู้ประมูลได้"
            ForeColor       =   &H00C00000&
            Height          =   195
            Left            =   1665
            TabIndex        =   111
            Top             =   210
            Width           =   960
         End
         Begin VB.Label Label20 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่บัตรประชาชน"
            ForeColor       =   &H00C00000&
            Height          =   195
            Left            =   1290
            TabIndex        =   110
            Top             =   630
            Width           =   1335
         End
         Begin VB.Label Label21 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อบริษัท"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   2010
            TabIndex        =   109
            Top             =   3405
            Width           =   615
         End
         Begin VB.Label Label22 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่ทะเบียนการค้า"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1230
            TabIndex        =   108
            Top             =   3030
            Width           =   1395
         End
         Begin VB.Label Label29 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเหตุ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1950
            TabIndex        =   107
            Top             =   3795
            Width           =   675
         End
         Begin VB.Label Label30 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5130
            TabIndex        =   106
            Top             =   4200
            Width           =   285
         End
         Begin VB.Label Label23 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ยอดขายรวม"
            ForeColor       =   &H00C00000&
            Height          =   195
            Left            =   1770
            TabIndex        =   105
            Top             =   4200
            Width           =   855
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "บ้านเลขที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1965
            TabIndex        =   104
            Top             =   1020
            Width           =   660
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่จำหน่าย"
            ForeColor       =   &H00C00000&
            Height          =   195
            Left            =   6330
            TabIndex        =   103
            Top             =   4200
            Width           =   885
         End
         Begin VB.Label Label48 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ออกบัตร"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6315
            TabIndex        =   102
            Top             =   630
            Width           =   900
         End
         Begin VB.Label Label57 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ซอย"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6225
            TabIndex        =   101
            Top             =   1410
            Width           =   300
         End
         Begin VB.Label Label52 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "อาคาร/หมู่บ้าน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1605
            TabIndex        =   100
            Top             =   1410
            Width           =   1020
         End
         Begin VB.Label Label59 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ที่อยู่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   2325
            TabIndex        =   99
            Top             =   4560
            Width           =   300
         End
      End
      Begin VB.Frame fraHistory 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   405
         Left            =   30
         TabIndex        =   160
         Top             =   6330
         Width           =   11415
         Begin EMS.SmartTextBox txtCreateDate 
            Height          =   315
            Left            =   3750
            TabIndex        =   78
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
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9480
            TabIndex        =   80
            Top             =   90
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
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   870
            TabIndex        =   77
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
            Left            =   6510
            TabIndex        =   79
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
         Begin VB.Label Label60 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3030
            TabIndex        =   164
            Top             =   105
            Width           =   690
         End
         Begin VB.Label Label24 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   360
            TabIndex        =   163
            Top             =   105
            Width           =   480
         End
         Begin VB.Label Label9 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้แก้ไข "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5910
            TabIndex        =   162
            Top             =   90
            Width           =   555
         End
         Begin VB.Label Label8 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่แก้ไข "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   8670
            TabIndex        =   161
            Top             =   105
            Width           =   765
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
         Height          =   810
         Left            =   60
         TabIndex        =   97
         Top             =   120
         Width           =   11475
         Begin VB.CommandButton cmdFindDocNo 
            Caption         =   "..."
            Height          =   315
            Left            =   10575
            TabIndex        =   4
            Top             =   90
            Width           =   405
         End
         Begin VB.CommandButton cmdFindAnnounce 
            Caption         =   "..."
            Height          =   315
            Left            =   2925
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   450
            Width           =   405
         End
         Begin VB.CommandButton cmdDate 
            DownPicture     =   "frmEMSSD07.frx":1508
            Height          =   315
            Index           =   0
            Left            =   6660
            Picture         =   "frmEMSSD07.frx":1C08
            Style           =   1  'Graphical
            TabIndex        =   2
            TabStop         =   0   'False
            Top             =   90
            Width           =   405
         End
         Begin VB.CheckBox chkDenyAll_Flag 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ผู้ซื้อไม่มารับของทั้งหมด"
            Height          =   345
            Left            =   1230
            TabIndex        =   0
            Top             =   60
            Width           =   1995
         End
         Begin EMS.SmartTextBox txtBudgetYear 
            Height          =   315
            Left            =   5535
            TabIndex        =   7
            TabStop         =   0   'False
            Top             =   450
            Width           =   1065
            _ExtentX        =   1879
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtP126_DocNo 
            Height          =   315
            Left            =   8685
            TabIndex        =   3
            Top             =   90
            Width           =   1860
            _ExtentX        =   3281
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
            Left            =   5535
            TabIndex        =   1
            Top             =   90
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            Enabled         =   0   'False
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtAnnounceNo 
            Height          =   315
            Left            =   1245
            TabIndex        =   5
            Top             =   450
            Width           =   1650
            _ExtentX        =   2910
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
         Begin EMS.SmartTextBox txtAnnounceDate 
            Height          =   315
            Left            =   8685
            TabIndex        =   8
            TabStop         =   0   'False
            Top             =   450
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            InputStyle      =   1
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
         Begin VB.Label Label15 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ พ.1-26"
            ForeColor       =   &H00C00000&
            Height          =   195
            Index           =   0
            Left            =   4635
            TabIndex        =   159
            Top             =   120
            Width           =   825
         End
         Begin VB.Label Label16 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ประจำปีงบประมาณ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4155
            TabIndex        =   158
            Top             =   510
            Width           =   1305
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่ พ.1-26"
            ForeColor       =   &H000000FF&
            Height          =   195
            Left            =   7745
            TabIndex        =   157
            Top             =   120
            Width           =   870
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่ประกาศ"
            ForeColor       =   &H00C00000&
            Height          =   195
            Left            =   270
            TabIndex        =   156
            Top             =   510
            Width           =   930
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปิดประกาศ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   7520
            TabIndex        =   155
            Top             =   510
            Width           =   1095
         End
      End
      Begin EMS_Control.SmartTab stbDetail 
         Height          =   375
         Left            =   60
         TabIndex        =   9
         TabStop         =   0   'False
         Top             =   990
         Width           =   8805
         _ExtentX        =   15531
         _ExtentY        =   661
         CaptionColor    =   4210752
         BeginProperty CaptionFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         DisableCaptionColor=   14737632
         FocusLineColor  =   0
         MenuStyle       =   0
         FixWidth        =   0   'False
      End
      Begin VB.Frame fraTab3_DocDesc 
         BackColor       =   &H00F6CB8E&
         Height          =   4995
         Left            =   60
         TabIndex        =   141
         Top             =   1350
         Visible         =   0   'False
         Width           =   11515
         Begin VB.Frame Frame2 
            BackColor       =   &H00F6CB8E&
            Height          =   1215
            Left            =   6540
            TabIndex        =   145
            Top             =   1980
            Width           =   3555
            Begin EMS.SmartTextBox txtAccComPayDocNo 
               Height          =   315
               Left            =   1500
               TabIndex        =   31
               TabStop         =   0   'False
               Top             =   270
               Width           =   1710
               _ExtentX        =   3016
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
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
            Begin EMS.SmartTextBox txtAccComPayDate 
               Height          =   315
               Left            =   1500
               TabIndex        =   34
               TabStop         =   0   'False
               Top             =   690
               Width           =   1710
               _ExtentX        =   3016
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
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
            Begin VB.Label Label44 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "เลขที่ใบเสร็จ"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   540
               TabIndex        =   147
               Top             =   330
               Width           =   900
            End
            Begin VB.Label Label40 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่ใบเสร็จ"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   585
               TabIndex        =   146
               Top             =   720
               Width           =   855
            End
         End
         Begin VB.Frame Frame1 
            BackColor       =   &H00F6CB8E&
            Height          =   1215
            Left            =   1950
            TabIndex        =   142
            Top             =   1980
            Width           =   3555
            Begin EMS.SmartTextBox txtAccDisPayDocNo 
               Height          =   315
               Left            =   1680
               TabIndex        =   30
               TabStop         =   0   'False
               Top             =   270
               Width           =   1710
               _ExtentX        =   3016
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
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
            Begin EMS.SmartTextBox txtAccDisPayDate 
               Height          =   315
               Left            =   1680
               TabIndex        =   33
               TabStop         =   0   'False
               Top             =   690
               Width           =   1710
               _ExtentX        =   3016
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               Enabled         =   0   'False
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
            Begin VB.Label Label36 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่มัดจำใบเสร็จ"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   390
               TabIndex        =   144
               Top             =   750
               Width           =   1230
            End
            Begin VB.Label Label32 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "เลขที่มัดจำใบเสร็จ"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   345
               TabIndex        =   143
               Top             =   330
               Width           =   1275
            End
         End
         Begin VB.OptionButton optPay 
            BackColor       =   &H00F6CB8E&
            Caption         =   "ข้าพเจ้าได้ชำระเงินทั้งหมด เป็นค่าซื้อของทั้งหมดทันที"
            Height          =   315
            Index           =   0
            Left            =   1665
            TabIndex        =   18
            Top             =   870
            Width           =   4095
         End
         Begin VB.OptionButton optPay 
            BackColor       =   &H00F6CB8E&
            Caption         =   "ข้าพเจ้าได้ชำระเงินมัดจำ ทันที"
            Height          =   315
            Index           =   1
            Left            =   1665
            TabIndex        =   21
            Top             =   1230
            Width           =   4095
         End
         Begin VB.CommandButton cmdPrintPayout 
            Caption         =   "พิมพ์บันทึกข้อตกลง"
            Height          =   375
            Left            =   9660
            TabIndex        =   48
            Top             =   4470
            Width           =   1755
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   2
            Left            =   7095
            Picture         =   "frmEMSSD07.frx":2308
            Style           =   1  'Graphical
            TabIndex        =   14
            TabStop         =   0   'False
            Top             =   450
            Width           =   375
         End
         Begin EMS.SmartTextBox txtNoteWriteAt 
            Height          =   315
            Left            =   1665
            TabIndex        =   12
            Top             =   450
            Width           =   3300
            _ExtentX        =   5821
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin MSMask.MaskEdBox MskDate 
            Height          =   315
            Index           =   2
            Left            =   5790
            TabIndex        =   13
            Top             =   450
            Width           =   1275
            _ExtentX        =   2249
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtNoteErnPercent 
            Height          =   315
            Left            =   2415
            TabIndex        =   24
            Top             =   1590
            Width           =   960
            _ExtentX        =   1693
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   100
            MaxLength       =   6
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
         Begin EMS.SmartTextBox txtNoteErnAmt 
            Height          =   315
            Left            =   4560
            TabIndex        =   25
            Top             =   1590
            Width           =   1740
            _ExtentX        =   3069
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
         Begin EMS.SmartTextBox txtNoteRemainAmt 
            Height          =   315
            Left            =   8370
            TabIndex        =   26
            TabStop         =   0   'False
            Top             =   1590
            Width           =   1740
            _ExtentX        =   3069
            _ExtentY        =   556
            Alignment       =   1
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
         Begin VB.Label Label31 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   10155
            TabIndex        =   154
            Top             =   1650
            Width           =   285
         End
         Begin VB.Label Label28 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ค้างชำระเป็นเงิน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   7160
            TabIndex        =   153
            Top             =   1650
            Width           =   1170
         End
         Begin VB.Label Label27 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6360
            TabIndex        =   152
            Top             =   1650
            Width           =   285
         End
         Begin VB.Label Label26 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ร้อยละ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1935
            TabIndex        =   151
            Top             =   1650
            Width           =   450
         End
         Begin VB.Label Label25 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "คิดเป็นเงิน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3740
            TabIndex        =   150
            Top             =   1650
            Width           =   780
         End
         Begin VB.Label Label19 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5445
            TabIndex        =   149
            Top             =   510
            Width           =   315
         End
         Begin VB.Label Label17 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "เขียนที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1110
            TabIndex        =   148
            Top             =   480
            Width           =   495
         End
      End
      Begin VB.Frame fraTab4_P126Desc 
         BackColor       =   &H00F6CB8E&
         Height          =   4995
         Left            =   60
         TabIndex        =   119
         Top             =   1350
         Visible         =   0   'False
         Width           =   11515
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   10
            Left            =   10215
            Picture         =   "frmEMSSD07.frx":2A08
            Style           =   1  'Graphical
            TabIndex        =   76
            TabStop         =   0   'False
            Top             =   2790
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   9
            Left            =   10215
            Picture         =   "frmEMSSD07.frx":3108
            Style           =   1  'Graphical
            TabIndex        =   72
            TabStop         =   0   'False
            Top             =   1260
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   8
            Left            =   6255
            Picture         =   "frmEMSSD07.frx":3808
            Style           =   1  'Graphical
            TabIndex        =   68
            TabStop         =   0   'False
            Top             =   2760
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   7
            Left            =   6255
            Picture         =   "frmEMSSD07.frx":3F08
            Style           =   1  'Graphical
            TabIndex        =   64
            TabStop         =   0   'False
            Top             =   1260
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   6
            Left            =   2325
            Picture         =   "frmEMSSD07.frx":4608
            Style           =   1  'Graphical
            TabIndex        =   60
            TabStop         =   0   'False
            Top             =   4380
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   5
            Left            =   2325
            Picture         =   "frmEMSSD07.frx":4D08
            Style           =   1  'Graphical
            TabIndex        =   56
            TabStop         =   0   'False
            Top             =   2790
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   4
            Left            =   2325
            Picture         =   "frmEMSSD07.frx":5408
            Style           =   1  'Graphical
            TabIndex        =   52
            TabStop         =   0   'False
            Top             =   1260
            Width           =   375
         End
         Begin EMS.SmartTextBox txtPosition 
            Height          =   315
            Index           =   4
            Left            =   1020
            TabIndex        =   50
            Top             =   870
            Width           =   2400
            _ExtentX        =   4233
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   100
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "ช่างเครื่องกลชำนาญงาน"
            Id              =   ""
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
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
            Index           =   4
            Left            =   1020
            TabIndex        =   51
            Top             =   1260
            Width           =   1275
            _ExtentX        =   2249
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtPosition 
            Height          =   315
            Index           =   5
            Left            =   1020
            TabIndex        =   54
            Top             =   2400
            Width           =   2400
            _ExtentX        =   4233
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   100
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "ช่างเครื่องกลชำนาญงาน"
            Id              =   ""
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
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
            Index           =   5
            Left            =   1020
            TabIndex        =   55
            Top             =   2790
            Width           =   1275
            _ExtentX        =   2249
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtPosition 
            Height          =   315
            Index           =   6
            Left            =   1020
            TabIndex        =   58
            Top             =   3990
            Width           =   2400
            _ExtentX        =   4233
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   100
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "ช่างเครื่องกลชำนาญงาน"
            Id              =   ""
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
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
            Index           =   6
            Left            =   1020
            TabIndex        =   59
            Top             =   4380
            Width           =   1275
            _ExtentX        =   2249
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtPosition 
            Height          =   315
            Index           =   7
            Left            =   4950
            TabIndex        =   62
            Top             =   870
            Width           =   2400
            _ExtentX        =   4233
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   100
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "ช่างเครื่องกลชำนาญงาน"
            Id              =   ""
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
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
            Index           =   7
            Left            =   4950
            TabIndex        =   63
            Top             =   1260
            Width           =   1275
            _ExtentX        =   2249
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtPosition 
            Height          =   315
            Index           =   8
            Left            =   4950
            TabIndex        =   66
            Top             =   2400
            Width           =   2400
            _ExtentX        =   4233
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   100
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "ช่างเครื่องกลชำนาญงาน"
            Id              =   ""
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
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
            Index           =   8
            Left            =   4950
            TabIndex        =   67
            Top             =   2790
            Width           =   1275
            _ExtentX        =   2249
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtPosition 
            Height          =   315
            Index           =   9
            Left            =   8910
            TabIndex        =   70
            Top             =   870
            Width           =   2400
            _ExtentX        =   4233
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   100
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "ช่างเครื่องกลชำนาญงาน"
            Id              =   ""
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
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
            Index           =   9
            Left            =   8910
            TabIndex        =   71
            Top             =   1260
            Width           =   1275
            _ExtentX        =   2249
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtPosition 
            Height          =   315
            Index           =   10
            Left            =   8910
            TabIndex        =   74
            Top             =   2400
            Width           =   2400
            _ExtentX        =   4233
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   100
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "ช่างเครื่องกลชำนาญงาน"
            Id              =   ""
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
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
            Index           =   10
            Left            =   8910
            TabIndex        =   75
            Top             =   2790
            Width           =   1275
            _ExtentX        =   2249
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.ComboSelect cboName 
            Height          =   315
            Index           =   4
            Left            =   1020
            TabIndex        =   49
            Top             =   480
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
         Begin EMS.ComboSelect cboName 
            Height          =   315
            HelpContextID   =   5
            Index           =   5
            Left            =   1020
            TabIndex        =   53
            Top             =   2010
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
         Begin EMS.ComboSelect cboName 
            Height          =   315
            Index           =   6
            Left            =   1020
            TabIndex        =   57
            Top             =   3600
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
         Begin EMS.ComboSelect cboName 
            Height          =   315
            Index           =   7
            Left            =   4950
            TabIndex        =   61
            Top             =   480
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
         Begin EMS.ComboSelect cboName 
            Height          =   315
            Index           =   8
            Left            =   4950
            TabIndex        =   65
            Top             =   2010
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
         Begin EMS.ComboSelect cboName 
            Height          =   315
            Index           =   9
            Left            =   8910
            TabIndex        =   69
            Top             =   480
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
         Begin EMS.ComboSelect cboName 
            Height          =   315
            Index           =   10
            Left            =   8910
            TabIndex        =   73
            Top             =   2010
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
         Begin VB.Label Label58 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   8490
            TabIndex        =   140
            Top             =   2850
            Width           =   360
         End
         Begin VB.Label Label56 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   8250
            TabIndex        =   139
            Top             =   2430
            Width           =   600
         End
         Begin VB.Label Label55 
            BackStyle       =   0  'Transparent
            Caption         =   "หัวหน้าหน่วยงาน"
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   7680
            TabIndex        =   138
            Top             =   2070
            Width           =   1290
         End
         Begin VB.Label Label54 
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้อนุมัติ"
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   8310
            TabIndex        =   137
            Top             =   510
            Width           =   1020
         End
         Begin VB.Label Label53 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   8250
            TabIndex        =   136
            Top             =   900
            Width           =   600
         End
         Begin VB.Label Label51 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   8490
            TabIndex        =   135
            Top             =   1320
            Width           =   360
         End
         Begin VB.Label Label50 
            BackStyle       =   0  'Transparent
            Caption         =   "หัวหน้าพัสดุ"
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   4110
            TabIndex        =   134
            Top             =   2040
            Width           =   840
         End
         Begin VB.Label Label49 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   4320
            TabIndex        =   133
            Top             =   2430
            Width           =   600
         End
         Begin VB.Label Label47 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   4560
            TabIndex        =   132
            Top             =   2850
            Width           =   360
         End
         Begin VB.Label Label46 
            BackStyle       =   0  'Transparent
            Caption         =   "เจ้าหน้าที่พัสดุ"
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   3960
            TabIndex        =   131
            Top             =   480
            Width           =   1020
         End
         Begin VB.Label Label45 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   4320
            TabIndex        =   130
            Top             =   900
            Width           =   600
         End
         Begin VB.Label Label43 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   4560
            TabIndex        =   129
            Top             =   1320
            Width           =   360
         End
         Begin VB.Label Label42 
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ส่งมอบ"
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   360
            TabIndex        =   128
            Top             =   3660
            Width           =   840
         End
         Begin VB.Label Label41 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   330
            TabIndex        =   127
            Top             =   4020
            Width           =   600
         End
         Begin VB.Label Label39 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   570
            TabIndex        =   126
            Top             =   4440
            Width           =   360
         End
         Begin VB.Label Label38 
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ลงบัญชีจ่าย"
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   90
            TabIndex        =   125
            Top             =   2040
            Width           =   990
         End
         Begin VB.Label Label37 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   360
            TabIndex        =   124
            Top             =   2430
            Width           =   600
         End
         Begin VB.Label Label35 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   600
            TabIndex        =   123
            Top             =   2850
            Width           =   360
         End
         Begin VB.Label Label34 
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ตรวจทาน"
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   180
            TabIndex        =   122
            Top             =   480
            Width           =   840
         End
         Begin VB.Label Label33 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   360
            TabIndex        =   121
            Top             =   900
            Width           =   600
         End
         Begin VB.Label Label14 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   600
            TabIndex        =   120
            Top             =   1320
            Width           =   360
         End
      End
      Begin VB.Label lblStatus 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "สถานะ :"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   10980
         TabIndex        =   165
         Top             =   1080
         Width           =   555
      End
   End
End
Attribute VB_Name = "frmEMSSD07"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSSD07"
Private Const SCREEN_ID = "EMSSD07"
Private Const TITLE_NAME = "บันทึกข้อมูลผลการขายทอดตลาด"

Private mDetailDeny As Boolean
Private mDetailNotDeny As Boolean

Private mConPrv() As String
Private mConPrvID As String
Private mConPrvName As String

Private Const CONST_SEND_ACC_CONFIRM As String = "A" 'Approve
Private Const CONST_SEND_ACC_CANCEL As String = "C" 'Cancel Approve
Private Enum SEND_ACC_TYPE
   SEND_CONFIRM = 0
   SEND_CANCEL
End Enum

Private Const CONST_CANCEL_P126 As String = "Y"
Private Const CONST_NOT_CANCEL_P126 As String = "N"
Private Enum P126_CANCEL_TYPE
   T_CANCEL = 0
   T_NOT_CANCEL
End Enum

Private Const CONST_RCP_STATUS_Y As String = "Y" 'ใช้งาน
Private Const CONST_RCP_STATUS_N As String = "N" 'ยกเลิก
Private Const CONST_RCP_STATUS_X As String = "X" 'ยังไม่ออกใบเสร็จ


Private Const CONST_CODE_PAY_SOME As String = "P" 'ชำระเงินบางส่วน
Private Const CONST_CODE_PAY_FULL As String = "C" 'ชำระเงินครบ
Private Const CONST_OPT_PAY_SOME As Integer = 1
Private Const CONST_OPT_PAY_FULL As Integer = 0

Private mRoleCode() As String

Private Enum D07_TAB
   TAB_1_BIDDER
   TAB_2_OFF_EQ
   TAB_3_NOTE
   TAB_4_P126
   TAB_COUNT
End Enum

Private Enum GCOL
   C_ORDER_NO = 0
   
   C_OFF_EQ_TYPE_NAME
   C_OFF_EQ_MAKE_NAME
   C_ASSET_OFF_EQ_NAME
   C_OFF_EQ_NO
   
   C_QUANTITY
   C_PRICE_MIN
   C_PRICE_SALES_DISP
   
   ' Hidden Data ------------------
   C_OFF_DISPOSAL_D_ID
   
   C_JN5_ID
   C_JN5_DOC_NO
   C_JN5_ORG_ID
   C_JN5_ORG_CODE
   C_JN5_ORG_SUBCODE
   C_JN5_ORG_NAME
   C_JN5_BUDGET_TYPE
   C_JN5_DOC_DATE
   C_JN5_BUDGET_YEAR
   C_JN5_FLAG_YEARLY
   C_JN5_D_ID
   
   C_OFF_EQ_TYPE_ID
   C_OFF_EQ_TYPE_CODE
   C_ASSET_OFF_EQ_ID
   C_ASSET_OFF_EQ_CODE
   C_OFF_EQ_ID
   C_OFF_EQ_PROPERTY
   C_OFF_EQ_MODEL
   C_OFF_EQ_SERIAL_NO
   
   C_UNIT_ID
   C_UNIT_CODE
   C_UNIT_SHORT_NAME
   C_OFF_EQ_MAKE_ID
   C_OFF_EQ_MAKE_CODE
   
   C_PRICE_SALES
   
   C_UNIT_PRICE
   C_CURRENT_PRICE
   C_LAST_SALES_PRICE
   
   C_REMARK
   C_P126_CUT_DEPREC_ID
   C_CANCEL_ANN_FLAG_D
   C_CANCEL_ANN_REASON_D
   C_FIX_PRICE_FLAG
   C_DENY_FLAG
   C_DISPOSAL_METHOD_NAME
   
   C_COUNT
End Enum

'!!! DO NOT CHANGE THESE ORDER IT'S VERY IMPORTANT !!!
'-----------------------------------------------------
'!!! CONTROL INDEX TOO !!!
Private Enum MD_INDEX 'MSK_DATE => MD
   I_DISPOSAL_DATE = 1
   I_NOTE_WRITE_DATE = 2
   I_BIDDER_CARD_ID_DATE = 3
   I_AUDIT_NAME = 4
   I_ACC_NAME = 5
   I_SENDER_NAME = 6
   I_STORE_NAME = 7
   I_HEAD_STORE_NAME = 8
   I_APPR_NAME = 9
   I_HEAD_OFF_NAME = 10

   C_COUNT
End Enum

Private iMode As Enum_ScrMode
Private dMode As Enum_ScrMode

'------------ Grid ------------
Private mCGridEx As CGridEX
Private mCArray As CgrdArray
'------------------------------

Private Type T_P126_DOC_INFO
   P126_DOC_NO As String
   P126_ID As String
   DISPOSAL_ID As String
   DOC_STATUS As String
   PAY_STATUS As String
   RCP_STATUS As String
   '-------------------
   ORG_ID As String
   BUDGET_TYPE As String
End Type

Private Const APPR_PART_DISPOSAL_ACC_YES = "Y"
Private Const APPR_PART_DISPOSAL_ACC_NO = "N"

Public Event UnloadForm()

Private mP126_DocInfo As T_P126_DOC_INFO

Private mObjectCode As String

Public Property Let ObjectCode(pValue As String)
   mObjectCode = pValue
End Property

'-------------------------------------------------------------------------------
'------ Service Caller Functions -----------------------------------------------
'-------------------------------------------------------------------------------
Private Function LoadData() As Boolean
   On Error GoTo ErrHandle
   Dim lngSin As Long
   Dim lngSout As Long
   Dim sServiceName As String

   Dim i As Long, lngRowCount As Long
   Dim cls As clsPipeData
   Dim pData() As String
   
   Dim sMasterData As String

   mCArray.Clear

   lngSin = gSaSc.SASDAlloc
   
   sServiceName = "E13_GetOffDisposalP126"
   
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, "SERVICE_OPTION", gConst_EXACTLY_METHOD_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   
   If mP126_DocInfo.P126_ID <> "" Then
      If Not SASDAddVar(gSaSc, lngSin, "OFF_P126_ID", mP126_DocInfo.P126_ID) Then GoTo BEFORE_EXIT
   ElseIf mP126_DocInfo.P126_DOC_NO <> "" Then
      If Not SASDAddVar(gSaSc, lngSin, "P126_DOC_NO", mP126_DocInfo.P126_DOC_NO) Then GoTo BEFORE_EXIT
   Else
      Call MsgBox("Coding << BUG >> OFF_P126_ID && P126_DOC_NO are gone", vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSaSc, lngSin, "DISPOSAL_METHOD_ID", gConstDISPOSAL_METHOD_ID_1) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Add_Data_Fail) Then GoTo BEFORE_EXIT
   ' ทำไว้เพราะ Service ส่งข้อความ PUT_THAI_MSG เป็นข้อความเต็ม
   ' ทำให้ข้อความไม่สามารถมา CONCAT กับข้อความในฟังก์ชัน SASDShow_Return_Get ได้
   ' เลยเอาไว้แสดงข้อความ "ไม่พบข้อมูล" อย่างเดียว
   If SASDGetValue(gSaSc, lngSout, "RET_CODE") = RET_DATA_NOT_FOUND Then
      If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   Else
      If Not SASDShow_Return_None(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   End If
   
   mP126_DocInfo.P126_ID = SASDGetValue(gSaSc, lngSout, "OFF_P126_ID")
   mP126_DocInfo.DISPOSAL_ID = SASDGetValue(gSaSc, lngSout, "OFF_DISPOSAL_ID")
   mP126_DocInfo.ORG_ID = SASDGetValue(gSaSc, lngSout, "ORG_ID")
   mP126_DocInfo.BUDGET_TYPE = SASDGetValue(gSaSc, lngSout, "BUDGET_TYPE")
   mP126_DocInfo.P126_DOC_NO = SASDGetValue(gSaSc, lngSout, "P126_DOC_NO")
   
   txtP126_DocNo.Text = mP126_DocInfo.P126_DOC_NO
   MskDate(0).Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "P126_DOC_DATE"), , True)
   
   txtAnnounceNo.Text = SASDGetValue(gSaSc, lngSout, "DOC_NO")
   txtAnnounceDate.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "DOC_DATE"))
   txtBudgetYear.Text = SASDGetValue(gSaSc, lngSout, "BUDGET_YEAR")
   
   txtBidderName.Text = SASDGetValue(gSaSc, lngSout, "BIDDER_NAME")
   sMasterData = FormatCardId(SASDGetValue(gSaSc, lngSout, "BIDDER_CARD_ID"), False)
   If sMasterData <> "" Then
      mskBidderCardID.Text = sMasterData
   End If
   MskDate(MD_INDEX.I_BIDDER_CARD_ID_DATE).Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "BIDDER_CARD_ISSUE_DATE"), , True)
   txtBidderAddress.Text = SASDGetValue(gSaSc, lngSout, "BIDDER_ADDRESS")
   txtBidderNo.Text = SASDGetValue(gSaSc, lngSout, "BIDDER_NO")
   txtBidderMoo.Text = SASDGetValue(gSaSc, lngSout, "BIDDER_MOO")
   txtBidderBuilding.Text = SASDGetValue(gSaSc, lngSout, "BIDDER_BUILDING")
   txtBidderRoad.Text = SASDGetValue(gSaSc, lngSout, "BIDDER_ROAD")
   txtBidderSoi.Text = SASDGetValue(gSaSc, lngSout, "BIDDER_SOI")
   txtBidderTumbon.Text = SASDGetValue(gSaSc, lngSout, "BIDDER_TUMBON")
   txtBidderAmphur.Text = SASDGetValue(gSaSc, lngSout, "BIDDER_AMPHUR")
   
   sMasterData = SASDGetValue(gSaSc, lngSout, "BIDDER_PROVINCE")
   If sMasterData <> "" Then
      cboProvince.Text = sMasterData
   End If
   
   txtBidderCompany.Text = SASDGetValue(gSaSc, lngSout, "BIDDER_COMPANY")
   txtBidderCompNo.Text = SASDGetValue(gSaSc, lngSout, "BIDDER_COMP_NO")
   txtBidderRemark.Text = SASDGetValue(gSaSc, lngSout, "REMARK")
   
   txtTotalPrice.Text = SASDGetValue(gSaSc, lngSout, "TOTAL_PRICE")
   MskDate(MD_INDEX.I_DISPOSAL_DATE).Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "DISPOSAL_DATE"), , True)

   txtNoteWriteAt.Text = SASDGetValue(gSaSc, lngSout, "NOTE_WRITE_AT")
   MskDate(MD_INDEX.I_NOTE_WRITE_DATE).Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "NOTE_WRITE_DATE"), , True)
   
   Call SetPayType(SASDGetValue(gSaSc, lngSout, "NOTE_PAY_TYPE"))
   
   txtNoteErnPercent.Text = SASDGetValue(gSaSc, lngSout, "NOTE_ERN_PERCENT")
   txtNoteErnAmt.Text = SASDGetValue(gSaSc, lngSout, "NOTE_ERN_AMT")
   txtNoteRemainAmt.Text = SASDGetValue(gSaSc, lngSout, "NOTE_REMAIN_AMT")
   
   txtAccDisPayDocNo.Text = SASDGetValue(gSaSc, lngSout, "ACC_DIS_PAY_DOC_NO")
   txtAccDisPayDate.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "ACC_DIS_PAY_DATE"))
   txtAccComPayDocNo.Text = SASDGetValue(gSaSc, lngSout, "ACC_COM_PAY_DOC_NO")
   txtAccComPayDate.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "ACC_COM_PAY_DATE"))
   
   For i = MD_INDEX.I_AUDIT_NAME To MD_INDEX.I_HEAD_OFF_NAME
      cboName(i).Text = SASDGetValue(gSaSc, lngSout, "P126_" & mRoleCode(i) & "_NAME")
      txtPosition(i).Text = SASDGetValue(gSaSc, lngSout, "P126_" & mRoleCode(i) & "_POS")
      MskDate(i).Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "P126_" & mRoleCode(i) & "_DATE"), , True)
   Next i
   
   sMasterData = SASDGetValue(gSaSc, lngSout, "DENY_ALL_FLAG")
   If sMasterData = FLAG_Y Then
      chkDenyAll_Flag.value = vbChecked
   Else
      chkDenyAll_Flag.value = vbUnchecked
   End If
   
   txtCreateUser.Text = SASDGetValue(gSaSc, lngSout, "CREATE_USER")
   txtCreateDate.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "CREATE_DATETIME"))
   txtUpdateUser.Text = SASDGetValue(gSaSc, lngSout, "UPDATE_USER")
   txtUpdateDate.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "UPDATE_DATETIME"))
   
   mP126_DocInfo.DOC_STATUS = SASDGetValue(gSaSc, lngSout, "DOC_STATUS")
   mP126_DocInfo.PAY_STATUS = SASDGetValue(gSaSc, lngSout, "PAY_STATUS")
   mP126_DocInfo.RCP_STATUS = SASDGetValue(gSaSc, lngSout, "RCP_STATUS")
   
   If mP126_DocInfo.DOC_STATUS = "Y" Then
        lblStatus.Caption = "สถานะ : ปรับปรุงสถานะครุภัณฑ์แล้ว"
   ElseIf mP126_DocInfo.DOC_STATUS = "X" Then
        lblStatus.Caption = "สถานะ : ยกเลิกผลการขายทอดตลาด"
   ElseIf mP126_DocInfo.PAY_STATUS = "S" Then
        lblStatus.Caption = "สถานะ : ส่งชำระเงินแล้ว"
   ElseIf mP126_DocInfo.PAY_STATUS = "P" Then
        lblStatus.Caption = "สถานะ : ชำระเงินแล้วบางส่วน"
   ElseIf mP126_DocInfo.PAY_STATUS = "C" Then
        lblStatus.Caption = "สถานะ : ชำระเงินครบแล้ว"
   Else: lblStatus.Caption = ""
   End If
   
   lngRowCount = val(SASDGetValue(gSaSc, lngSout, ROW_COUNT))
   If lngRowCount = 0 Then
      LoadData = True
      GoTo BEFORE_EXIT
   End If
   
   ReDim pData(GCOL.C_COUNT) As String
   Set cls = New clsPipeData
   With cls
      If Not .init(gSaSc, ColumnPipe, lngRowCount, GCOL.C_COUNT, lngSout) Then GoTo BEFORE_EXIT
      
      Call .SetValue(GCOL.C_OFF_DISPOSAL_D_ID, "OFF_DISPOSAL_D_ID")
      Call .SetValue(GCOL.C_JN5_ID, "JN5_ID")
      Call .SetValue(GCOL.C_JN5_ORG_ID, "JN5_ORG_ID")
      Call .SetValue(GCOL.C_JN5_ORG_CODE, "JN5_ORG_CODE")
      Call .SetValue(GCOL.C_JN5_ORG_SUBCODE, "JN5_ORG_SUBCODE")
      Call .SetValue(GCOL.C_JN5_ORG_NAME, "JN5_ORG_NAME")
      Call .SetValue(GCOL.C_JN5_BUDGET_TYPE, "JN5_BUDGET_TYPE")
      Call .SetValue(GCOL.C_JN5_DOC_NO, "JN5_DOC_NO")
      Call .SetValue(GCOL.C_JN5_DOC_DATE, "JN5_DOC_DATE")
      Call .SetValue(GCOL.C_JN5_BUDGET_YEAR, "JN5_BUDGET_YEAR")
      Call .SetValue(GCOL.C_JN5_FLAG_YEARLY, "JN5_FLAG_YEARLY")
      Call .SetValue(GCOL.C_JN5_D_ID, "JN5_D_ID")
      Call .SetValue(GCOL.C_OFF_EQ_TYPE_ID, "OFF_EQ_TYPE_ID")
      Call .SetValue(GCOL.C_OFF_EQ_TYPE_CODE, "OFF_EQ_TYPE_CODE")
      Call .SetValue(GCOL.C_OFF_EQ_TYPE_NAME, "OFF_EQ_TYPE_NAME")
      Call .SetValue(GCOL.C_ASSET_OFF_EQ_ID, "ASSET_OFF_EQ_ID")
      Call .SetValue(GCOL.C_ASSET_OFF_EQ_CODE, "ASSET_OFF_EQ_CODE")
      Call .SetValue(GCOL.C_ASSET_OFF_EQ_NAME, "ASSET_OFF_EQ_NAME")
      Call .SetValue(GCOL.C_OFF_EQ_ID, "OFF_EQ_ID")
      Call .SetValue(GCOL.C_OFF_EQ_NO, "OFF_EQ_NO")
      Call .SetValue(GCOL.C_OFF_EQ_PROPERTY, "OFF_EQ_PROPERTY")
      Call .SetValue(GCOL.C_OFF_EQ_MODEL, "OFF_EQ_MODEL")
      Call .SetValue(GCOL.C_OFF_EQ_SERIAL_NO, "OFF_EQ_SERIAL_NO")
      Call .SetValue(GCOL.C_UNIT_ID, "UNIT_ID")
      Call .SetValue(GCOL.C_UNIT_CODE, "UNIT_CODE")
      Call .SetValue(GCOL.C_UNIT_SHORT_NAME, "UNIT_SHORT_NAME")
      Call .SetValue(GCOL.C_OFF_EQ_MAKE_ID, "OFF_EQ_MAKE_ID")
      Call .SetValue(GCOL.C_OFF_EQ_MAKE_CODE, "OFF_EQ_MAKE_CODE")
      Call .SetValue(GCOL.C_OFF_EQ_MAKE_NAME, "OFF_EQ_MAKE_NAME")
      Call .SetValue(GCOL.C_UNIT_PRICE, "UNIT_PRICE")
      Call .SetValue(GCOL.C_QUANTITY, "QUANTITY")
      Call .SetValue(GCOL.C_LAST_SALES_PRICE, "LAST_SALES_PRICE")
      Call .SetValue(GCOL.C_CURRENT_PRICE, "CURRENT_PRICE")
      Call .SetValue(GCOL.C_PRICE_MIN, "PRICE_MIN")
      Call .SetValue(GCOL.C_PRICE_SALES, "PRICE_SALES")
      Call .SetValue(GCOL.C_REMARK, "REMARK")
      Call .SetValue(GCOL.C_P126_CUT_DEPREC_ID, "P126_CUT_DEPREC_ID")
      Call .SetValue(GCOL.C_CANCEL_ANN_FLAG_D, "CANCEL_ANN_FLAG_D")
      Call .SetValue(GCOL.C_CANCEL_ANN_REASON_D, "CANCEL_ANN_REASON_D")
      Call .SetValue(GCOL.C_FIX_PRICE_FLAG, "FIX_PRICE_FLAG")
      Call .SetValue(GCOL.C_DENY_FLAG, "DENY_FLAG")

      For i = 1 To lngRowCount
      
         pData(GCOL.C_ORDER_NO) = CStr(i)
      
         pData(GCOL.C_OFF_DISPOSAL_D_ID) = .GetValue(GCOL.C_OFF_DISPOSAL_D_ID)
         
         pData(GCOL.C_JN5_ID) = .GetValue(GCOL.C_JN5_ID)
         pData(GCOL.C_JN5_ORG_ID) = .GetValue(GCOL.C_JN5_ORG_ID)
         pData(GCOL.C_JN5_ORG_CODE) = .GetValue(GCOL.C_JN5_ORG_CODE)
         pData(GCOL.C_JN5_ORG_SUBCODE) = .GetValue(GCOL.C_JN5_ORG_SUBCODE)
         pData(GCOL.C_JN5_ORG_NAME) = .GetValue(GCOL.C_JN5_ORG_NAME)
         pData(GCOL.C_JN5_BUDGET_TYPE) = .GetValue(GCOL.C_JN5_BUDGET_TYPE)
         pData(GCOL.C_JN5_DOC_NO) = .GetValue(GCOL.C_JN5_DOC_NO)
         pData(GCOL.C_JN5_DOC_DATE) = .GetValue(GCOL.C_JN5_DOC_DATE)
         pData(GCOL.C_JN5_BUDGET_YEAR) = .GetValue(GCOL.C_JN5_BUDGET_YEAR)
         pData(GCOL.C_JN5_FLAG_YEARLY) = .GetValue(GCOL.C_JN5_FLAG_YEARLY)
         pData(GCOL.C_JN5_D_ID) = .GetValue(GCOL.C_JN5_D_ID)
         pData(GCOL.C_OFF_EQ_TYPE_ID) = .GetValue(GCOL.C_OFF_EQ_TYPE_ID)
         pData(GCOL.C_OFF_EQ_TYPE_CODE) = .GetValue(GCOL.C_OFF_EQ_TYPE_CODE)
         pData(GCOL.C_OFF_EQ_TYPE_NAME) = .GetValue(GCOL.C_OFF_EQ_TYPE_NAME)
         pData(GCOL.C_ASSET_OFF_EQ_ID) = .GetValue(GCOL.C_ASSET_OFF_EQ_ID)
         pData(GCOL.C_ASSET_OFF_EQ_CODE) = .GetValue(GCOL.C_ASSET_OFF_EQ_CODE)
         pData(GCOL.C_ASSET_OFF_EQ_NAME) = .GetValue(GCOL.C_ASSET_OFF_EQ_NAME)
         pData(GCOL.C_OFF_EQ_ID) = .GetValue(GCOL.C_OFF_EQ_ID)
         pData(GCOL.C_OFF_EQ_NO) = .GetValue(GCOL.C_OFF_EQ_NO)
         pData(GCOL.C_OFF_EQ_PROPERTY) = .GetValue(GCOL.C_OFF_EQ_PROPERTY)
         pData(GCOL.C_OFF_EQ_MODEL) = .GetValue(GCOL.C_OFF_EQ_MODEL)
         pData(GCOL.C_OFF_EQ_SERIAL_NO) = .GetValue(GCOL.C_OFF_EQ_SERIAL_NO)
         pData(GCOL.C_UNIT_ID) = .GetValue(GCOL.C_UNIT_ID)
         pData(GCOL.C_UNIT_CODE) = .GetValue(GCOL.C_UNIT_CODE)
         pData(GCOL.C_UNIT_SHORT_NAME) = .GetValue(GCOL.C_UNIT_SHORT_NAME)
         pData(GCOL.C_OFF_EQ_MAKE_ID) = .GetValue(GCOL.C_OFF_EQ_MAKE_ID)
         pData(GCOL.C_OFF_EQ_MAKE_CODE) = .GetValue(GCOL.C_OFF_EQ_MAKE_CODE)
         pData(GCOL.C_OFF_EQ_MAKE_NAME) = .GetValue(GCOL.C_OFF_EQ_MAKE_NAME)
         pData(GCOL.C_UNIT_PRICE) = .GetValue(GCOL.C_UNIT_PRICE)
         pData(GCOL.C_QUANTITY) = .GetValue(GCOL.C_QUANTITY)
         pData(GCOL.C_LAST_SALES_PRICE) = .GetValue(GCOL.C_LAST_SALES_PRICE)
         pData(GCOL.C_CURRENT_PRICE) = .GetValue(GCOL.C_CURRENT_PRICE)
         pData(GCOL.C_PRICE_MIN) = Format_Number(.GetValue(GCOL.C_PRICE_MIN))
         pData(GCOL.C_PRICE_SALES) = .GetValue(GCOL.C_PRICE_SALES)
         pData(GCOL.C_REMARK) = .GetValue(GCOL.C_REMARK)
         pData(GCOL.C_P126_CUT_DEPREC_ID) = .GetValue(GCOL.C_P126_CUT_DEPREC_ID)
         pData(GCOL.C_CANCEL_ANN_FLAG_D) = .GetValue(GCOL.C_CANCEL_ANN_FLAG_D)
         pData(GCOL.C_CANCEL_ANN_REASON_D) = .GetValue(GCOL.C_CANCEL_ANN_REASON_D)
         pData(GCOL.C_FIX_PRICE_FLAG) = .GetValue(GCOL.C_FIX_PRICE_FLAG)
         pData(GCOL.C_DENY_FLAG) = .GetValue(GCOL.C_DENY_FLAG)
         
         pData(GCOL.C_PRICE_SALES_DISP) = Format_Number(pData(GCOL.C_PRICE_SALES))

         mCArray.Add pData
      Next i
   End With

   LoadData = True

BEFORE_EXIT:
   mCGridEx.Rebind
   If Not cls Is Nothing Then Set cls = Nothing
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   If Not cls Is Nothing Then Set cls = Nothing
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function LoadData_DisPosal() As Boolean
   On Error GoTo ErrHandle
   Dim lngSin As Long
   Dim lngSout As Long
   Dim sServiceName As String

   Dim lngRowCount As Long
   Dim cls As clsPipeData
   Dim pData() As String

   Dim sAnnDocNo As String

   lngSin = gSaSc.SASDAlloc
   
   sServiceName = "E13_GetOffDisposal"
   
   sAnnDocNo = Trim$(txtAnnounceNo.Text)
   If mP126_DocInfo.ORG_ID = "" Then
      mP126_DocInfo.ORG_ID = gUser.ORG_ID
   End If
   
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, "SERVICE_OPTION", gConst_EXACTLY_METHOD_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "PROCESS_OPTION", "D") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", mP126_DocInfo.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "DOC_NO", sAnnDocNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "DOC_STATUS", "O") Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   ' ทำไว้เพราะ Service ส่งข้อความ PUT_THAI_MSG เป็นข้อความเต็ม
   ' ทำให้ข้อความไม่สามารถมา CONCAT กับข้อความในฟังก์ชัน SASDShow_Return_Get ได้
   ' เลยเอาไว้แสดงข้อความ "ไม่พบข้อมูล" อย่างเดียว
   If SASDGetValue(gSaSc, lngSout, "RET_CODE") = RET_DATA_NOT_FOUND Then
      If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   Else
      If Not SASDShow_Return_None(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   End If
   
   mP126_DocInfo.DISPOSAL_ID = SASDGetValue(gSaSc, lngSout, "OFF_DISPOSAL_ID")
   txtAnnounceNo.Text = SASDGetValue(gSaSc, lngSout, "DOC_NO")
   txtBudgetYear.Text = SASDGetValue(gSaSc, lngSout, "BUDGET_YEAR")
   txtAnnounceDate.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "DOC_DATE"), , True)
   
   LoadData_DisPosal = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   If Not cls Is Nothing Then Set cls = Nothing
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   If Not cls Is Nothing Then Set cls = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "LoadData_Disposal")
   Err.Raise gErrhandler.LastErrNo, "LoadData_Disposal", gErrhandler.LastErrMsg
End Function

Private Function AddCommonVars(gSaSc As SASc_5, lngSin As Long) As Boolean
   On Error GoTo ErrHandle

   Dim i As Integer

   Dim in_OFF_DISPOSAL_ID As String
   Dim in_Org_ID As String
   Dim in_BUDGET_TYPE As String
   Dim in_P126_DOC_NO As String
   Dim in_P126_DOC_DATE As String
   Dim in_BIDDER_NAME As String
   Dim in_BIDDER_CARD_ID As String
   Dim in_BIDDER_CARD_ISSUE_DATE As String
   Dim in_BIDDER_ADDRESS As String
   Dim in_BIDDER_NO As String
   Dim in_BIDDER_MOO As String
   Dim in_BIDDER_BUILDING As String
   Dim in_BIDDER_ROAD As String
   Dim in_BIDDER_SOI As String
   Dim in_BIDDER_TUMBON As String
   Dim in_BIDDER_AMPHUR As String
   Dim in_BIDDER_PROVINCE As String
   Dim in_BIDDER_COMPANY As String
   Dim in_BIDDER_COMP_NO As String
   Dim in_REMARK As String
   Dim in_TOTAL_PRICE As String
   Dim in_DISPOSAL_DATE As String
   Dim in_NOTE_WRITE_AT As String
   Dim in_NOTE_WRITE_DATE As String
   Dim in_NOTE_PAY_TYPE As String
   Dim in_NOTE_ERN_PERCENT As String
   Dim in_NOTE_ERN_AMT As String
   Dim in_NOTE_REMAIN_AMT As String
   Dim in_ACC_DIS_PAY_DOC_NO As String
   Dim in_ACC_DIS_PAY_DATE As String
   Dim in_ACC_COM_PAY_DOC_NO As String
   Dim in_ACC_COM_PAY_DATE As String

   Dim in_DENY_ALL_FLAG As String

   AddCommonVars = False
   
   'Precondition Data ------------------------------------
   
   in_OFF_DISPOSAL_ID = mP126_DocInfo.DISPOSAL_ID
   in_Org_ID = IIf(mP126_DocInfo.ORG_ID <> "", mP126_DocInfo.ORG_ID, gUser.ORG_ID)
   in_BUDGET_TYPE = IIf(mP126_DocInfo.BUDGET_TYPE <> "", mP126_DocInfo.BUDGET_TYPE, gCurrBudgetEquipType)
   in_P126_DOC_NO = Trim$(txtP126_DocNo.Text)
   in_P126_DOC_DATE = DateDMY2YMD(MskDate(0).Text)
   
   in_BIDDER_NAME = Trim$(txtBidderName.Text)
   in_BIDDER_CARD_ID = Replace$(mskBidderCardID.Text, "-", "")
   in_BIDDER_CARD_ISSUE_DATE = DateDMY2YMD(MskDate(MD_INDEX.I_BIDDER_CARD_ID_DATE).Text)
   in_BIDDER_ADDRESS = Trim$(txtBidderAddress.Text)
   in_BIDDER_NO = Trim$(txtBidderNo.Text)
   in_BIDDER_MOO = Trim$(txtBidderMoo.Text)
   in_BIDDER_BUILDING = Trim$(txtBidderBuilding.Text)
   in_BIDDER_ROAD = Trim$(txtBidderRoad.Text)
   in_BIDDER_SOI = Trim$(txtBidderSoi.Text)
   in_BIDDER_TUMBON = Trim$(txtBidderTumbon.Text)
   in_BIDDER_AMPHUR = Trim$(txtBidderAmphur.Text)
   in_BIDDER_PROVINCE = cboProvince.Text
   in_BIDDER_COMPANY = Trim$(txtBidderCompany.Text)
   in_BIDDER_COMP_NO = Trim$(txtBidderCompNo.Text)
   in_REMARK = Trim$(txtBidderRemark.Text)
   in_TOTAL_PRICE = Trim$(UnFormat_Number(txtTotalPrice.Text))
   in_DISPOSAL_DATE = DateDMY2YMD(MskDate(MD_INDEX.I_DISPOSAL_DATE).Text)
   
   in_NOTE_WRITE_AT = Trim$(txtNoteWriteAt.Text)
   in_NOTE_WRITE_DATE = DateDMY2YMD(MskDate(MD_INDEX.I_NOTE_WRITE_DATE).Text)
   in_NOTE_PAY_TYPE = IIf(optPay(CONST_OPT_PAY_FULL).value = True, CONST_CODE_PAY_FULL, CONST_CODE_PAY_SOME)
   in_NOTE_ERN_PERCENT = Trim$(txtNoteErnPercent.Text)
   in_NOTE_ERN_AMT = UnFormat_Number(Trim$(txtNoteErnAmt.Text))
   in_NOTE_REMAIN_AMT = UnFormat_Number(Trim$(txtNoteRemainAmt.Text))
   
   in_ACC_DIS_PAY_DOC_NO = Trim$(txtAccDisPayDocNo.Text)
   in_ACC_DIS_PAY_DATE = DateDMY2YMD(txtAccDisPayDate.Text)
   in_ACC_COM_PAY_DOC_NO = Trim$(txtAccComPayDocNo.Text)
   in_ACC_COM_PAY_DATE = DateDMY2YMD(txtAccComPayDate.Text)
   
   in_DENY_ALL_FLAG = IIf(chkDenyAll_Flag.value = vbChecked, FLAG_Y, FLAG_N)
   
   '------------------------------------------------------

   If Not SASDAddVar(gSaSc, lngSin, "OFF_DISPOSAL_ID", in_OFF_DISPOSAL_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", in_Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_TYPE", in_BUDGET_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "P126_DOC_NO", in_P126_DOC_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "P126_DOC_DATE", in_P126_DOC_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BIDDER_NAME", in_BIDDER_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BIDDER_CARD_ID", in_BIDDER_CARD_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BIDDER_CARD_ISSUE_DATE", in_BIDDER_CARD_ISSUE_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BIDDER_ADDRESS", in_BIDDER_ADDRESS) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BIDDER_NO", in_BIDDER_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BIDDER_MOO", in_BIDDER_MOO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BIDDER_BUILDING", in_BIDDER_BUILDING) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BIDDER_ROAD", in_BIDDER_ROAD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BIDDER_SOI", in_BIDDER_SOI) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BIDDER_TUMBON", in_BIDDER_TUMBON) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BIDDER_AMPHUR", in_BIDDER_AMPHUR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BIDDER_PROVINCE", in_BIDDER_PROVINCE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BIDDER_COMPANY", in_BIDDER_COMPANY) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BIDDER_COMP_NO", in_BIDDER_COMP_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "REMARK", in_REMARK) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "TOTAL_PRICE", in_TOTAL_PRICE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "DISPOSAL_DATE", in_DISPOSAL_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "NOTE_WRITE_AT", in_NOTE_WRITE_AT) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "NOTE_WRITE_DATE", in_NOTE_WRITE_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "NOTE_PAY_TYPE", in_NOTE_PAY_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "NOTE_ERN_PERCENT", in_NOTE_ERN_PERCENT) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "NOTE_ERN_AMT", in_NOTE_ERN_AMT) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "NOTE_REMAIN_AMT", in_NOTE_REMAIN_AMT) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ACC_DIS_PAY_DOC_NO", in_ACC_DIS_PAY_DOC_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ACC_DIS_PAY_DATE", in_ACC_DIS_PAY_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ACC_COM_PAY_DOC_NO", in_ACC_COM_PAY_DOC_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ACC_COM_PAY_DATE", in_ACC_COM_PAY_DATE) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "DENY_ALL_FLAG", in_DENY_ALL_FLAG) Then GoTo BEFORE_EXIT
   
   For i = MD_INDEX.I_AUDIT_NAME To MD_INDEX.I_HEAD_OFF_NAME
      If Not SASDAddVar(gSaSc, lngSin, "P126_" & mRoleCode(i) & "_NAME", cboName(i).Text) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, lngSin, "P126_" & mRoleCode(i) & "_POS", txtPosition(i).Text) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, lngSin, "P126_" & mRoleCode(i) & "_DATE", DateDMY2YMD(MskDate(i).Text)) Then GoTo BEFORE_EXIT
   Next i
   
   '---- Detail
   If Not SASDAddVar(gSaSc, lngSin, "REC_COUNT", mCArray.ItemCount) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVarPipe(gSaSc, lngSin, "OFF_DISPOSAL_D_ID", mCArray, GCOL.C_OFF_DISPOSAL_D_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVarPipe(gSaSc, lngSin, "PRICE_SALES", mCArray, UnFormat_Number(GCOL.C_PRICE_SALES)) Then GoTo BEFORE_EXIT
   If Not SASDAddVarPipe(gSaSc, lngSin, "FIX_PRICE_FLAG", mCArray, GCOL.C_FIX_PRICE_FLAG) Then GoTo BEFORE_EXIT
   If Not SASDAddVarPipe(gSaSc, lngSin, "DENY_FLAG", mCArray, GCOL.C_DENY_FLAG) Then GoTo BEFORE_EXIT
   
   AddCommonVars = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddCommonVars")
   Err.Raise gErrhandler.LastErrNo, "AddCommonVars", gErrhandler.LastErrMsg
End Function

Private Function InsertData() As Boolean
   On Error GoTo ErrHandle
   Dim lngSin As Long
   Dim lngSout As Long
   Dim sServiceName As String
   
   InsertData = False
   
   sServiceName = "E13_InsOffDisposalP126"
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not AddCommonVars(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Add_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_None(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   '-------- Get Value of OFF_P126_ID
   mP126_DocInfo.P126_ID = SASDGetValue(gSaSc, lngSout, "OFF_P126_ID")
   
   InsertData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "InsertData")
   Err.Raise gErrhandler.LastErrNo, "InsertData", gErrhandler.LastErrMsg
End Function

Private Function UpdateData() As Boolean
   On Error GoTo ErrHandle
   Dim lngSin As Long
   Dim lngSout As Long
   Dim sServiceName As String
   
   UpdateData = False
   
   sServiceName = "E13_UpdOffDisposalP126"
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "OFF_P126_ID", mP126_DocInfo.P126_ID) Then GoTo BEFORE_EXIT
   
   If Not AddCommonVars(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Add_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_None(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   UpdateData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "Updatedata")
   Err.Raise gErrhandler.LastErrNo, "Updatedata", gErrhandler.LastErrMsg
End Function

Private Function DeleteData() As Boolean
   On Error GoTo ErrHandle
   Dim lngSin As Long
   Dim lngSout As Long
   Dim mServiceName As String
   
   lngSin = gSaSc.SASDAlloc
   
   mServiceName = "E13_DelOffDisposalP126"
   
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", mP126_DocInfo.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_TYPE", mP126_DocInfo.BUDGET_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "OFF_P126_ID", mP126_DocInfo.P126_ID) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, mServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_None(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   DeleteData = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function

Private Function ApprOffEqStatus() As Boolean
   On Error GoTo ErrHandle
   Dim lngSin As Long
   Dim lngSout As Long
   Dim sServiceName As String
   
   lngSin = gSaSc.SASDAlloc
   
   sServiceName = "E13_ApprOffEqStatus"
   
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "OFF_P126_ID", mP126_DocInfo.P126_ID) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_None(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   ApprOffEqStatus = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ApprOffEqStatus")
   Err.Raise gErrhandler.LastErrNo, "ApprOffEqStatus", gErrhandler.LastErrMsg
End Function

Private Function CancelOffEqStatus() As Boolean
   On Error GoTo ErrHandle
   Dim lngSin As Long
   Dim lngSout As Long
   Dim sServiceName As String
   
   lngSin = gSaSc.SASDAlloc
   
   sServiceName = "E13_CancelOffEqStatus"
   
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "OFF_P126_ID", mP126_DocInfo.P126_ID) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_None(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   CancelOffEqStatus = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "CancelOffEqStatus")
   Err.Raise gErrhandler.LastErrNo, "CancelOffEqStatus", gErrhandler.LastErrMsg
End Function

Private Function ApprOffDispAcc(enApprType As SEND_ACC_TYPE) As Boolean
   On Error GoTo ErrHandle
   Dim lngSin As Long
   Dim lngSout As Long
   Dim sServiceName As String
   
   Dim strServiceOption As String
   Dim strPartP126ID As String

   ApprOffDispAcc = False
   
   sServiceName = "E13_ApprOffDispAcc"
   
   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   Select Case enApprType
      Case SEND_ACC_TYPE.SEND_CONFIRM
         strServiceOption = CONST_SEND_ACC_CONFIRM
      Case SEND_ACC_TYPE.SEND_CANCEL
         strServiceOption = CONST_SEND_ACC_CANCEL
   End Select
   
   If Not SASDAddVar(gSaSc, lngSin, "SERVICE_OPTION", strServiceOption) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "OFF_P126_ID", mP126_DocInfo.P126_ID) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_None(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   ApprOffDispAcc = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ApprOffDispAcc")
   Err.Raise gErrhandler.LastErrNo, "ApprOffDispAcc", gErrhandler.LastErrMsg
End Function

Private Function CancelOffDisposaP126(enCancelType As P126_CANCEL_TYPE) As Boolean
   On Error GoTo ErrHandle
   Dim lngSin As Long
   Dim lngSout As Long
   Dim sServiceName As String
   Dim sServiceOption As String
   
   CancelOffDisposaP126 = False

   sServiceName = "E13_CancelOffDisposalP126"
   Select Case enCancelType
      Case P126_CANCEL_TYPE.T_CANCEL
         sServiceOption = "Y"
      Case P126_CANCEL_TYPE.T_NOT_CANCEL
         sServiceOption = "N"
   End Select
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "SERVICE_OPTION", sServiceOption) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "OFF_P126_ID", mP126_DocInfo.P126_ID) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_None(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   CancelOffDisposaP126 = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "CancelOffDisposaP126")
   Err.Raise gErrhandler.LastErrNo, "CancelOffDisposaP126", gErrhandler.LastErrMsg
End Function

'-------------------------------------------------------------------------------
'------ GridData Insert, Update & Delete Functions -----------------------------
'-------------------------------------------------------------------------------

Private Function UpdateDetailData() As Boolean
   On Error GoTo ErrHandle

   Dim iRow As Long: iRow = grdData.RowIndex(grdData.Row)
   Dim pData() As String
   ReDim pData(GCOL.C_COUNT) As String
   
   pData(GCOL.C_FIX_PRICE_FLAG) = IIf(chkFixPrice.value = vbChecked, FLAG_Y, FLAG_N)
   pData(GCOL.C_PRICE_SALES) = Trim$(UnFormat_Number(txtPriceSale.Text))
   pData(GCOL.C_DENY_FLAG) = IIf(chkDeny_Flag.value = vbChecked, FLAG_Y, FLAG_N)
   
   mCArray(iRow, GCOL.C_FIX_PRICE_FLAG) = pData(GCOL.C_FIX_PRICE_FLAG)
   mCArray(iRow, GCOL.C_PRICE_SALES) = pData(GCOL.C_PRICE_SALES)
   mCArray(iRow, GCOL.C_PRICE_SALES_DISP) = Format_Number(pData(GCOL.C_PRICE_SALES))
   mCArray(iRow, GCOL.C_DENY_FLAG) = pData(GCOL.C_DENY_FLAG)
   
   Call CalcAvg_PriceSales
   
   mCGridEx.Rebind
   grdData.Row = iRow

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UpdateDetailData")
   Err.Raise gErrhandler.LastErrNo, "UpdateDetailData", gErrhandler.LastErrMsg
End Function

'-------------------------------------------------------------------------------
'------ End Of GridData Insert, Update & Delete Functions ----------------------
'-------------------------------------------------------------------------------
Private Sub CalcNoteErnAmt()
On Error GoTo ErrHandle

   Dim dblTotalPrice As Double
   Dim dblPercent As Double
   Dim dblErnAmt As Double
   Dim dblRemainAmt As Double

   dblPercent = val(UnFormat_Number(txtNoteErnPercent.Text))
   If dblPercent > 100 And dblPercent < 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, " ร้อยละมีค่ามากกว่า 0 แต่ไม่เกิน 100"), , _
         vbExclamation, MSG_TITLE_EXCLAMATION)
      txtNoteErnPercent.SetFocus
   Else
      dblTotalPrice = val(UnFormat_Number(txtTotalPrice.Text))
      dblErnAmt = (dblTotalPrice / 100) * dblPercent
      txtNoteErnAmt.Text = Format$(dblErnAmt, "#,##0.00")
      
      dblRemainAmt = dblTotalPrice - dblErnAmt
      txtNoteRemainAmt.Text = Format$(dblRemainAmt, "#,##0.00")
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalcNoteErnAmt")
   Err.Raise gErrhandler.LastErrNo, "CalcNoteErnAmt", gErrhandler.LastErrMsg
End Sub

Private Sub CalcAvg_PriceSales()
   On Error GoTo ErrHandle
   Dim dblTotal As Double
   Dim dblSumPriceMin As Double
   Dim dblPriceMin As Double
   Dim dblPriceSales As Double
   Dim dblLastSumPrice As Double
   
   Dim i As Long
   Dim lastNFlag As Long
   If mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   
   dblTotal = val(UnFormat_Number(txtTotalPrice.Text))
   dblSumPriceMin = 0
   For i = 1 To mCArray.ItemCount
      If (mCArray(i, GCOL.C_FIX_PRICE_FLAG)) = FLAG_Y Then
         If val(UnFormat_Number(mCArray(i, GCOL.C_PRICE_SALES))) <= dblTotal Then
            dblTotal = dblTotal - val(UnFormat_Number(mCArray(i, GCOL.C_PRICE_SALES)))
         End If
      Else
         dblPriceMin = val(UnFormat_Number(mCArray(i, GCOL.C_PRICE_MIN)))
         dblSumPriceMin = dblSumPriceMin + dblPriceMin
         lastNFlag = i
      End If
   Next
   
   dblLastSumPrice = 0
   For i = 1 To mCArray.ItemCount
      dblPriceSales = 0
      If (mCArray(i, GCOL.C_FIX_PRICE_FLAG)) = FLAG_N Then
         If dblTotal > 0 And dblSumPriceMin > 0 Then
            dblPriceMin = val(UnFormat_Number(mCArray(i, GCOL.C_PRICE_MIN)))
            dblPriceSales = dblPriceMin * (dblTotal / dblSumPriceMin)
'            dblLastSumPrice = dblLastSumPrice + dblPriceSales
            dblLastSumPrice = dblLastSumPrice + val(UnFormat_Number(Format$(dblPriceSales, "#,##0.00")))
            
            If dblLastSumPrice > dblTotal Then
               dblLastSumPrice = dblLastSumPrice - dblPriceSales
               dblPriceSales = dblTotal - dblLastSumPrice
            ElseIf i = lastNFlag Then
               If dblLastSumPrice < dblTotal Then
                  dblPriceSales = dblPriceSales + (dblTotal - dblLastSumPrice)
               End If
            End If
         End If
         mCArray(i, GCOL.C_PRICE_SALES) = UnFormat_Number(Format_Number(dblPriceSales))
         mCArray(i, GCOL.C_PRICE_SALES_DISP) = Format_Number(dblPriceSales)
      Else
            dblPriceSales = val(UnFormat_Number(mCArray(i, GCOL.C_PRICE_SALES)))
            mCArray(i, GCOL.C_PRICE_SALES) = Format$(dblPriceSales, "#,##0.00")
      End If
   Next

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalcAvg_PriceSales")
   Err.Raise gErrhandler.LastErrNo, "CalcAvg_PriceSales", gErrhandler.LastErrMsg
End Sub

Private Sub ClearDetail()
   On Error GoTo ErrHandle

   chkDeny_Flag.value = vbUnchecked
   txtPriceSale.Text = ""
   chkFixPrice.value = vbUnchecked
   lblStatus.Caption = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearDetail")
   Err.Raise gErrhandler.LastErrNo, "ClearDetail", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
   On Error GoTo ErrHandle

   If mCArray.ItemCount = 0 Then
      mCGridEx.Rebind
      GoTo BEFORE_EXIT
   End If
   
   mCArray.Clear
   mCGridEx.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ClearDisposalDoc()
   On Error GoTo ErrHandle

   mP126_DocInfo.DISPOSAL_ID = ""
   
   txtAnnounceDate.Text = ""
   txtBudgetYear.Text = ""
   
   Call ClearGrid
   Call ClearDetail
   Call SetDetailMode(dMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearDisposalDoc")
   Err.Raise gErrhandler.LastErrNo, "ClearDisposalDoc", gErrhandler.LastErrMsg
End Sub

Private Sub ClearP126DocInfo()
   On Error GoTo ErrHandle
   
   mP126_DocInfo.P126_DOC_NO = ""
   mP126_DocInfo.P126_ID = ""
   mP126_DocInfo.DISPOSAL_ID = ""
   mP126_DocInfo.DOC_STATUS = ""
   mP126_DocInfo.PAY_STATUS = ""
   
   mP126_DocInfo.ORG_ID = ""
   mP126_DocInfo.BUDGET_TYPE = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearP126DocInfo")
   Err.Raise gErrhandler.LastErrNo, "ClearP126DocInfo", gErrhandler.LastErrMsg
End Sub

Private Sub ClearScreen(bClearID As Boolean, Optional bClearDocNo As Boolean = False)
   On Error GoTo ErrHandle

   Dim i As Long

   If bClearID Then
      mP126_DocInfo.P126_ID = ""
   End If
   
   If bClearDocNo Then
      txtP126_DocNo.Text = ""
   End If
   
   mP126_DocInfo.P126_DOC_NO = ""
   mP126_DocInfo.DISPOSAL_ID = ""
   mP126_DocInfo.DOC_STATUS = ""
   mP126_DocInfo.PAY_STATUS = ""
   mP126_DocInfo.RCP_STATUS = ""
   
   mP126_DocInfo.ORG_ID = ""
   mP126_DocInfo.BUDGET_TYPE = ""
   
   chkDenyAll_Flag.value = vbUnchecked
   MskDate(0).Text = gConstMskDate
   txtAnnounceNo.Text = ""
   txtBudgetYear.Text = ""
   txtAnnounceDate.Text = ""
   
   'TAB1-------------
   txtBidderName.Text = ""
   mskBidderCardID.Text = gConstCardIDFormat
   MskDate(MD_INDEX.I_BIDDER_CARD_ID_DATE).Text = gConstMskDate
   txtBidderNo.Text = ""
   txtBidderMoo.Text = ""
   txtBidderBuilding.Text = ""
   txtBidderSoi.Text = ""
   txtBidderRoad.Text = ""
   txtBidderTumbon.Text = ""
   txtBidderAmphur.Text = ""
   cboProvince.listindex = -1
   txtBidderCompNo.Text = ""
   txtBidderCompany.Text = ""
   txtBidderRemark.Text = ""
   txtTotalPrice.Text = ""
   MskDate(MD_INDEX.I_DISPOSAL_DATE).Text = gConstMskDate
   txtBidderAddress.Text = ""
   
   'TAB2-------------
   'Call ClearDetail()
   
   'TAB3-------------
   txtNoteWriteAt.Text = ""
   MskDate(MD_INDEX.I_NOTE_WRITE_DATE).Text = gConstMskDate
   optPay(CONST_OPT_PAY_FULL).value = False
   optPay(CONST_OPT_PAY_SOME).value = False
   txtNoteErnPercent.Text = ""
   txtNoteErnAmt.Text = ""
   txtNoteRemainAmt.Text = ""
   txtAccDisPayDocNo.Text = ""
   txtAccDisPayDate.Text = ""
   txtAccComPayDocNo.Text = ""
   txtAccComPayDate.Text = ""
   
   'TAB4-------------
   For i = MD_INDEX.I_AUDIT_NAME To MD_INDEX.I_HEAD_OFF_NAME
      cboName(i).Text = ""
      txtPosition(i).Text = ""
      MskDate(i).Text = gConstMskDate
   Next i
   
   'Buttom ----------------
   txtCreateUser.Text = ""
   txtCreateDate.Text = ""
   txtUpdateUser.Text = ""
   txtUpdateDate.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearScreen")
   Err.Raise gErrhandler.LastErrNo, "ClearScreen", gErrhandler.LastErrMsg
End Sub

Private Function ControlPermission() As Boolean
   On Error GoTo ErrHandle
   
   Me.tag = mObjectCode
   
   cmdAdd.tag = gE8_CMD_ADD
   cmdEdit.tag = gE8_CMD_EDIT
   cmdDelete.tag = gE8_CMD_DELETE
   cmdSearch.tag = gE8_CMD_SERACH
   cmdFindDocNo.tag = gE8_CMD_SERACH
   cmdApprOffEqStatus.tag = gE8_CMD_CONFIRM
   cmdCancelOffEqStatus.tag = gE8_CMD_CANCEL_CONFIRM
   cmdPrint.tag = gE8_CMD_PRINT
   cmdPrintPayout.tag = gE8_CMD_PRINT & "-PAYOUT"
   cmdSendACC.tag = "SEND-PAY"
   cmdCancelSendACC.tag = "CANCEL-SEND-PAY"
   cmdCancelP126.tag = "CANCEL-OFFEQ-DISP-Y"
   cmdNotCancelP126.tag = "CANCEL-OFFEQ-DISP-N"
   
   Call SetTagPermission(Me, mObjectCode, True)
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ControlPermission")
   Err.Raise gErrhandler.LastErrNo, "ControlPermission", gErrhandler.LastErrMsg
End Function

Private Sub DisplayTab(ByVal Index As D07_TAB)
   On Error GoTo ErrHandle

   fraTab1_BidWinner.Visible = False
   fraTab2_DOHDesc.Visible = False
   fraTab3_DocDesc.Visible = False
   fraTab4_P126Desc.Visible = False

   Select Case Index
      Case D07_TAB.TAB_1_BIDDER
         fraTab1_BidWinner.Visible = True
      Case D07_TAB.TAB_2_OFF_EQ
         fraTab2_DOHDesc.Visible = True
      Case D07_TAB.TAB_3_NOTE
         fraTab3_DocDesc.Visible = True
      Case D07_TAB.TAB_4_P126
         fraTab4_P126Desc.Visible = True
      Case Else
         fraTab1_BidWinner.Visible = True ' Default @ First Tab
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DisplayTab")
   Err.Raise gErrhandler.LastErrNo, "DisplayTab", gErrhandler.LastErrMsg
End Sub

Private Sub FillDetail()
   On Error GoTo ErrHandle
   Dim sTemp As String
   
   If mCArray.ItemCount = 0 Then
      Call ClearDetail
      GoTo BEFORE_EXIT
   End If
   
   If mCArray(grdData.RowIndex(grdData.Row), GCOL.C_FIX_PRICE_FLAG) = FLAG_N Then
      chkFixPrice.value = vbUnchecked
   Else
      chkFixPrice.value = vbChecked
   End If
   
   If mCArray(grdData.RowIndex(grdData.Row), GCOL.C_DENY_FLAG) = FLAG_N Then
      chkDeny_Flag.value = vbUnchecked
   Else
      chkDeny_Flag.value = vbChecked
   End If
   
   txtPriceSale.Text = Trim$(mCArray(grdData.RowIndex(grdData.Row), GCOL.C_PRICE_SALES))
   txtPriceSale.Locked = IIf(chkFixPrice.value = vbChecked, False, True)
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillDetail")
   Err.Raise gErrhandler.LastErrNo, "FillDetail", gErrhandler.LastErrMsg
End Sub

Private Sub InitCommitteeCombo()
   On Error GoTo ErrHandle
   Dim i As Integer

   For i = MD_INDEX.I_AUDIT_NAME To MD_INDEX.I_HEAD_OFF_NAME
      cboName(i).Clone = gCboOfficer
      cboName(i).LockLevel = cbsOffice
   Next i

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCommitteeCombo")
   Err.Raise gErrhandler.LastErrNo, "InitCommitteeCombo", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid()
   On Error GoTo ErrHandle
   Dim aCols() As GXColumn
   Dim nCols As Long
   Call Grid_Init_Default(grdData, False, True, True)
   
   Set mCArray = New CgrdArray
   Set mCGridEx = New CGridEX
   
   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "ลำดับที่", 2, jgexAlignCenter)
   
   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "ชื่อประเภทครุภัณฑ์", 3, jgexAlignLeft) 'C_OFF_EQ_TYPE_NAME
   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "ยี่ห้อ", 3, jgexAlignLeft) 'C_OFF_EQ_TYPE_NAME
   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "ชื่อครุภัณฑ์สำนักงาน", 3, jgexAlignLeft) 'C_ASSET_OFF_EQ_NAME
   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "หมายเลขครุภัณฑ์", 3, jgexAlignLeft) 'C_ASSET_OFF_EQ_NAME

   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "จำนวน", 2, jgexAlignRight)
   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "ราคาประเมินขั้นต่ำ", 4, jgexAlignRight)
      
   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "ราคาขายทอดตลาด", 4, jgexAlignRight)
      
   Call CrateGrid(grdData, aCols, 24, 375)
   Call mCArray.init(GCOL.C_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   
   With grdData.Columns
      .Item(1).Width = 615
      .Item(2).Width = 1665
      .Item(3).Width = 1410
      .Item(4).Width = 2025
      .Item(5).Width = 1695
      .Item(6).Width = 780
      .Item(7).Width = 1440
      .Item(8).Width = 1425
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub InitTab()
   On Error GoTo ErrHandle
   
   stbDetail.AddMenu ("รายละเอียดผู้ประมูลได้")
   stbDetail.AddMenu ("รายละเอียดครุภัณฑ์")
   stbDetail.AddMenu ("รายละเอียดบันทึกข้อตกลงฯ")
   stbDetail.AddMenu ("รายละเอียด พ.1-26")
   stbDetail.ShowMenu
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitTab")
   Err.Raise gErrhandler.LastErrNo, "InitTab", gErrhandler.LastErrMsg
End Sub

Private Sub InitUI()
   On Error GoTo ErrHandle

   fraButtons.Height = 450
   
   cmdCancelOffEqStatus.Top = cmdApprOffEqStatus.Top
   cmdCancelSendACC.Top = cmdSendACC.Top
   cmdNotCancelP126.Top = cmdCancelP126.Top
   
   cmdSave.Top = cmdAdd.Top
   cmdCancel.Top = cmdAdd.Top
   
   fraTab1_BidWinner.BackColor = COLOR_TAB_PANEL
   fraTab3_DocDesc.BackColor = COLOR_TAB_PANEL
   fraTab2_DOHDesc.BackColor = COLOR_TAB_PANEL
   fraTab4_P126Desc.BackColor = COLOR_TAB_PANEL
   Frame1.BackColor = COLOR_TAB_PANEL
   Frame2.BackColor = COLOR_TAB_PANEL
   chkDeny_Flag.BackColor = COLOR_TAB_PANEL
   chkFixPrice.BackColor = COLOR_TAB_PANEL
   optPay(CONST_OPT_PAY_FULL).BackColor = COLOR_TAB_PANEL
   optPay(CONST_OPT_PAY_SOME).BackColor = COLOR_TAB_PANEL

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitUI")
   Err.Raise gErrhandler.LastErrNo, "InitUI", gErrhandler.LastErrMsg
End Sub

Private Sub OnOptType_Click(ByVal Index As Integer)
On Error GoTo ErrHandle

   Select Case Index
      Case CONST_OPT_PAY_FULL ' เต็มจำนวน
         txtNoteErnPercent.Locked = True
         txtNoteErnAmt.Locked = False
      Case CONST_OPT_PAY_SOME ' มัดจำ
         txtNoteErnPercent.Locked = False
         txtNoteErnAmt.Locked = False
      Case Else
         txtNoteErnPercent.Locked = True
         txtNoteErnAmt.Locked = True
   End Select
   
   txtNoteRemainAmt.enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnOptType_Click")
   Err.Raise gErrhandler.LastErrNo, "OnOptType_Click", gErrhandler.LastErrMsg
End Sub

Private Function PrepareDetailData() As String()
   On Error GoTo ErrHandle

   Dim pData(GCOL.C_COUNT - 1) As String
   
   pData(GCOL.C_PRICE_SALES) = Trim$(txtPriceSale.Text)
   If chkFixPrice.value = 1 Then
      pData(GCOL.C_FIX_PRICE_FLAG) = FLAG_Y
   Else
      pData(GCOL.C_FIX_PRICE_FLAG) = FLAG_N
   End If
   
   If chkDeny_Flag.value = 1 Then
      pData(GCOL.C_DENY_FLAG) = FLAG_Y
   Else
      pData(GCOL.C_DENY_FLAG) = FLAG_N
   End If
   
   PrepareDetailData = pData()

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrepareDetailData")
   Err.Raise gErrhandler.LastErrNo, "PrepareDetailData", gErrhandler.LastErrMsg
End Function

Private Sub Reorder_Seq()
   On Error GoTo ErrHandle
   Dim i As Integer

   For i = 1 To mCArray.ItemCount
      mCArray(i, GCOL.C_ORDER_NO) = i
   Next i

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Reorder_Seq")
   Err.Raise gErrhandler.LastErrNo, "Reorder_Seq", gErrhandler.LastErrMsg
End Sub

Private Sub SetCommitDate(CboSel As ComboSelect, Index As Integer)
   On Error GoTo ErrHandle

   If CboSel.Text = "" Then
      MskDate(Index).Text = gConstMskDate
   Else
      If MskDate(Index).Text <> gConstMskDate Then
         GoTo BEFORE_EXIT
      Else
         If Not Validate_Date(MskDate(MD_INDEX.I_AUDIT_NAME).Text, , , , False) Then GoTo BEFORE_EXIT
         MskDate(Index).Text = MskDate(MD_INDEX.I_AUDIT_NAME).Text
      End If
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetCommitDate")
   Err.Raise gErrhandler.LastErrNo, "SetCommitDate", gErrhandler.LastErrMsg
End Sub

Private Sub SetDetailMode(enScrMode As Enum_ScrMode)
   On Error GoTo ErrHandle
   Dim bGridHasData As Boolean: bGridHasData = mCArray.ItemCount > 0

   Select Case enScrMode
   
      Case Enum_ScrMode.Initial

         chkFixPrice.enabled = False
         txtPriceSale.Locked = True
         chkDeny_Flag.enabled = False

         cmdAddDetail.enabled = False
         cmdEditDetail.enabled = False
         cmdDeleteDetail.enabled = False

      Case Enum_ScrMode.Ready

            Dim sPayStatus As String: sPayStatus = mP126_DocInfo.PAY_STATUS
            If (sPayStatus <> P126_PAY_STATUS_NOT_PAY And sPayStatus <> "") Then
               chkFixPrice.enabled = False
               txtPriceSale.Locked = True
               cmdAddDetail.enabled = False
               cmdDeleteDetail.enabled = False
            Else
               chkFixPrice.enabled = True And bGridHasData
               txtPriceSale.Locked = IIf(chkFixPrice.value = vbUnchecked, True, False)

               cmdAddDetail.enabled = True
               cmdDeleteDetail.enabled = True And bGridHasData
            End If

            chkDeny_Flag.enabled = True And bGridHasData
            cmdEditDetail.enabled = True And bGridHasData

      Case Enum_ScrMode.Add
         
         chkFixPrice.enabled = False
         txtPriceSale.Locked = True
         chkDeny_Flag.enabled = False
      
         cmdAddDetail.enabled = False
         cmdEditDetail.enabled = False
         cmdDeleteDetail.enabled = False
   
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetDetailMode")
   Err.Raise gErrhandler.LastErrNo, "SetDetailMode", gErrhandler.LastErrMsg
End Sub

Private Sub SetTab1_Enabled(bEnabled As Boolean)
   On Error GoTo ErrHandle
   Dim bLocked As Boolean: bLocked = Not bEnabled
   Dim sPayStatus As String: sPayStatus = mP126_DocInfo.PAY_STATUS

   txtBidderName.Locked = IIf((sPayStatus <> P126_PAY_STATUS_NOT_PAY And sPayStatus <> ""), True, bLocked)
   txtTotalPrice.Locked = IIf((sPayStatus <> P126_PAY_STATUS_NOT_PAY And sPayStatus <> ""), True, bLocked)

   mskBidderCardID.enabled = bEnabled

   MskDate(MD_INDEX.I_BIDDER_CARD_ID_DATE).enabled = bEnabled
   cmdDate(MD_INDEX.I_BIDDER_CARD_ID_DATE).enabled = bEnabled

   txtBidderNo.Locked = IIf((sPayStatus <> P126_PAY_STATUS_NOT_PAY And sPayStatus <> ""), True, bLocked)
   txtBidderMoo.Locked = IIf((sPayStatus <> P126_PAY_STATUS_NOT_PAY And sPayStatus <> ""), True, bLocked)
   txtBidderBuilding.Locked = IIf((sPayStatus <> P126_PAY_STATUS_NOT_PAY And sPayStatus <> ""), True, bLocked)
   txtBidderSoi.Locked = IIf((sPayStatus <> P126_PAY_STATUS_NOT_PAY And sPayStatus <> ""), True, bLocked)
   txtBidderRoad.Locked = IIf((sPayStatus <> P126_PAY_STATUS_NOT_PAY And sPayStatus <> ""), True, bLocked)
   txtBidderTumbon.Locked = IIf((sPayStatus <> P126_PAY_STATUS_NOT_PAY And sPayStatus <> ""), True, bLocked)
   txtBidderAmphur.Locked = IIf((sPayStatus <> P126_PAY_STATUS_NOT_PAY And sPayStatus <> ""), True, bLocked)
   cboProvince.enabled = bEnabled
   txtBidderCompNo.Locked = bLocked
   txtBidderCompany.Locked = bLocked
   txtBidderRemark.Locked = bLocked

   MskDate(MD_INDEX.I_DISPOSAL_DATE).enabled = bEnabled
   cmdDate(MD_INDEX.I_DISPOSAL_DATE).enabled = bEnabled

   txtBidderAddress.Locked = bLocked

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTab1_Enabled")
   Err.Raise gErrhandler.LastErrNo, "SetTab1_Enabled", gErrhandler.LastErrMsg
End Sub

Private Sub SetTab2_Enabled(bEnabled As Boolean)
   On Error GoTo ErrHandle
   
   grdData.enabled = bEnabled
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTab2_Enabled")
   Err.Raise gErrhandler.LastErrNo, "SetTab2_Enabled", gErrhandler.LastErrMsg
End Sub

Private Sub SetTab3_Enabled(bEnabled As Boolean)
   On Error GoTo ErrHandle
   Dim bLocked As Boolean: bLocked = Not bEnabled

   txtNoteWriteAt.Locked = bLocked
   MskDate(MD_INDEX.I_NOTE_WRITE_DATE).enabled = bEnabled
   cmdDate(MD_INDEX.I_NOTE_WRITE_DATE).enabled = bEnabled
   
   optPay(CONST_OPT_PAY_FULL).enabled = bEnabled
   optPay(CONST_OPT_PAY_SOME).enabled = bEnabled
   
   If bEnabled Then
      Call OnOptType_Click(IIf(optPay(CONST_OPT_PAY_FULL).value, CONST_OPT_PAY_FULL, CONST_OPT_PAY_SOME))
   Else
      txtNoteErnAmt.Locked = bLocked
      txtNoteErnPercent.Locked = bLocked
   End If
   
   txtNoteRemainAmt.enabled = False
   
   '---- Always False
   txtAccDisPayDocNo.enabled = False
   txtAccDisPayDate.enabled = False
   txtAccComPayDocNo.enabled = False
   txtAccComPayDate.enabled = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTab3_Enabled")
   Err.Raise gErrhandler.LastErrNo, "SetTab3_Enabled", gErrhandler.LastErrMsg
End Sub

Private Sub SetTab4_Enabled(bEnabled As Boolean)
   On Error GoTo ErrHandle
   Dim bLocked As Boolean: bLocked = Not bEnabled
   Dim i As Integer

   For i = MD_INDEX.I_AUDIT_NAME To MD_INDEX.I_HEAD_OFF_NAME
      cboName(i).enabled = bEnabled
      txtPosition(i).Locked = bLocked
      MskDate(i).enabled = bEnabled
      cmdDate(i).enabled = bEnabled
   Next i

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTab4_Enabled")
   Err.Raise gErrhandler.LastErrNo, "SetTab4_Enabled", gErrhandler.LastErrMsg
End Sub

Private Sub SetEnabled_MasterButtons(bEnabled As Boolean)
   On Error GoTo ErrHandle
   Dim bVisible As Boolean: bVisible = bEnabled
   
   Dim IsBidderNotDeny As Boolean: IsBidderNotDeny = chkDenyAll_Flag.value = vbUnchecked
   
   Dim sDocStatus As String: sDocStatus = mP126_DocInfo.DOC_STATUS
   Dim sPayStatus As String: sPayStatus = mP126_DocInfo.PAY_STATUS
   Dim sRcpStatus As String: sRcpStatus = mP126_DocInfo.RCP_STATUS
      
   If sDocStatus = P126_OFF_EQ_DOC_STATUS_NO Then
      If sPayStatus = P126_PAY_STATUS_NOT_PAY Then
         cmdSendACC.Visible = bVisible
         cmdSendACC.enabled = bEnabled And cBoolTag(cmdSendACC.tag)
         
         cmdCancelSendACC.Visible = False
         cmdCancelSendACC.enabled = False
         
      ElseIf sPayStatus = P126_PAY_STATUS_SOME_PAY Or sPayStatus = P126_PAY_STATUS_COMPLETE_PAY Then
         cmdSendACC.Visible = False
         cmdSendACC.enabled = False
         
         cmdCancelSendACC.Visible = bVisible
         cmdCancelSendACC.enabled = False
      Else
         cmdSendACC.Visible = False
         cmdSendACC.enabled = False
         
         cmdCancelSendACC.Visible = bVisible
         cmdCancelSendACC.enabled = bEnabled And cBoolTag(cmdCancelSendACC.tag)
      End If
      
      If sRcpStatus = CONST_RCP_STATUS_N Then 'ยกเลิกใบเสร็จ
         cmdCancelP126.Visible = bVisible
         cmdCancelP126.enabled = bEnabled And cBoolTag(cmdCancelP126.tag)
         
         cmdNotCancelP126.Visible = False
         cmdNotCancelP126.enabled = False
      End If
      
      cmdApprOffEqStatus.Visible = bVisible
      cmdApprOffEqStatus.enabled = bEnabled 'And IsBidderNotDeny
      
      cmdCancelOffEqStatus.Visible = False
      cmdCancelOffEqStatus.enabled = False
      
   ElseIf sDocStatus = P126_OFF_EQ_DOC_STATUS_YES Then
      cmdApprOffEqStatus.Visible = False
      cmdApprOffEqStatus.enabled = False
      
      cmdCancelOffEqStatus.Visible = bVisible
      cmdCancelOffEqStatus.enabled = bEnabled And cBoolTag(cmdCancelOffEqStatus.tag)
      
      cmdSendACC.Visible = False
      cmdSendACC.enabled = False
      
      cmdCancelSendACC.Visible = bVisible
      cmdCancelSendACC.enabled = False
      
      cmdCancelP126.Visible = False
      cmdCancelP126.enabled = False
   
      cmdNotCancelP126.Visible = False
      cmdNotCancelP126.enabled = False
      
   ElseIf sDocStatus = P126_OFF_EQ_DOC_STATUS_CANCEL Then
      cmdApprOffEqStatus.Visible = bVisible
      cmdApprOffEqStatus.enabled = False
   
      cmdCancelOffEqStatus.Visible = False
      cmdCancelOffEqStatus.enabled = False
   
      cmdSendACC.Visible = bVisible
      cmdSendACC.enabled = False
      
      cmdCancelSendACC.Visible = False
      cmdCancelSendACC.enabled = False
   
      cmdCancelP126.Visible = False
      cmdCancelP126.enabled = False
   
      cmdNotCancelP126.Visible = bVisible
      cmdNotCancelP126.enabled = bEnabled And cBoolTag(cmdNotCancelP126.tag)
      
   Else
      cmdApprOffEqStatus.Visible = False
      cmdApprOffEqStatus.enabled = False
      cmdCancelOffEqStatus.Visible = False
      cmdCancelOffEqStatus.enabled = False
      
      cmdSendACC.Visible = False
      cmdSendACC.enabled = False
      cmdCancelSendACC.Visible = False
      cmdCancelSendACC.enabled = False
      
      cmdCancelP126.Visible = False
      cmdCancelP126.enabled = False
      cmdNotCancelP126.Visible = False
      cmdNotCancelP126.enabled = False
   End If

   '----- Master Buttons
   If sDocStatus = P126_OFF_EQ_DOC_STATUS_YES Or _
      (sDocStatus = P126_OFF_EQ_DOC_STATUS_CANCEL And _
       sRcpStatus = CONST_RCP_STATUS_N) Then
      cmdEdit.enabled = False
      cmdDelete.enabled = False
   ElseIf sPayStatus <> P126_PAY_STATUS_NOT_PAY And sDocStatus <> P126_OFF_EQ_DOC_STATUS_CANCEL Then
      cmdDelete.enabled = False
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetEnabled_MasterButtons")
   Err.Raise gErrhandler.LastErrNo, "SetEnabled_MasterButtons", gErrhandler.LastErrMsg
End Sub

Private Function SetLocalMode(enScrMode As Enum_ScrMode) As Boolean
   On Error GoTo ErrHandle
   
   Select Case enScrMode
      Case Enum_ScrMode.Initial
         '---- Master
         chkDenyAll_Flag.enabled = False
         MskDate(0).enabled = False
         cmdDate(0).enabled = False
         
         txtP126_DocNo.Locked = False
         cmdFindDocNo.enabled = True
         
         txtAnnounceNo.Locked = True
         cmdFindAnnounce.enabled = False
         
         cmdPrintPayout.enabled = False
                  
         '---- Tabs Control
         Call SetTab1_Enabled(False)
         Call SetTab2_Enabled(False)
         Call SetTab3_Enabled(False)
         Call SetTab4_Enabled(False)
         
         '---- MasterButtons
         Call SetEnabled_MasterButtons(False)
         
      Case Enum_ScrMode.Ready
         '---- Master
         chkDenyAll_Flag.enabled = False
         MskDate(0).enabled = False
         cmdDate(0).enabled = False
         
         txtP126_DocNo.Locked = False
         cmdFindDocNo.enabled = True
         
         txtAnnounceNo.Locked = True
         cmdFindAnnounce.enabled = False
        
         cmdPrintPayout.enabled = cBoolTag(cmdPrintPayout.tag)
         
         '---- Tabs Control
         Call SetTab1_Enabled(False)
         Call SetTab2_Enabled(True)
         Call SetTab3_Enabled(False)
         Call SetTab4_Enabled(False)
      
         '---- MasterButtons
         Call SetEnabled_MasterButtons(True)
      
      Case Enum_ScrMode.Add
         '---- Master
         chkDenyAll_Flag.enabled = False
         MskDate(0).enabled = True
         cmdDate(0).enabled = True
         
         txtP126_DocNo.Locked = False
         cmdFindDocNo.enabled = False
         
         txtAnnounceNo.Locked = False
         cmdFindAnnounce.enabled = True
         
         cmdPrintPayout.enabled = False
         
         '---- Tabs Control
         Call SetTab1_Enabled(True)
         Call SetTab2_Enabled(True)
         Call SetTab3_Enabled(True)
         Call SetTab4_Enabled(True)
         
         '---- MasterButtons
         Call SetEnabled_MasterButtons(False)
         
      Case Enum_ScrMode.Edit
         '---- Master
         chkDenyAll_Flag.enabled = True
         cmdFindDocNo.enabled = False
         txtAnnounceNo.Locked = True
         cmdFindAnnounce.enabled = False
         cmdPrintPayout.enabled = False
            
         Dim sPayStatus As String: sPayStatus = mP126_DocInfo.PAY_STATUS
         
         If sPayStatus <> P126_PAY_STATUS_NOT_PAY Then
            MskDate(0).enabled = False
            cmdDate(0).enabled = False
            txtP126_DocNo.Locked = True
            Call SetTab3_Enabled(False)
         Else
            MskDate(0).enabled = True
            cmdDate(0).enabled = True
            txtP126_DocNo.Locked = False
            Call SetTab3_Enabled(True)
         End If
         
         '---- Tabs Control
         Call SetTab1_Enabled(True)
         Call SetTab2_Enabled(True)
         Call SetTab4_Enabled(True)
                  
         '---- MasterButtons
         Call SetEnabled_MasterButtons(False)
         
   End Select
   
   '---- Always False
   txtBudgetYear.enabled = False
   txtAnnounceDate.enabled = False
   
   txtCreateUser.enabled = False
   txtCreateDate.enabled = False
   txtUpdateUser.enabled = False
   txtUpdateDate.enabled = False
     

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Function

Private Sub SetPayType(ByVal value As String)
   On Error GoTo ErrHandle
   
   If value = CONST_CODE_PAY_FULL Then
      optPay(CONST_OPT_PAY_FULL).value = True
   ElseIf value = CONST_CODE_PAY_SOME Then
      optPay(CONST_OPT_PAY_SOME).value = True
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetPayType")
   Err.Raise gErrhandler.LastErrNo, "SetPayType", gErrhandler.LastErrMsg
End Sub

Private Function ShowPopUpDisposal() As Boolean
   On Error GoTo ErrHandle
   
   Dim frm As frmEMSSD06s
   Set frm = New frmEMSSD06s
   
   Dim sOffEqID As String
   Dim sDocStatus As String
   
   frm.in_SERVICE_OPTION = gConst_EXACTLY_METHOD_ID
   frm.in_DISPOSAL_METHOD_ID = gConstDISPOSAL_METHOD_ID_1
   frm.in_DOC_STATUS = CONST_DOC_STATUS_OPEN_CODE
   frm.show vbModal
   
   If frm.gPopupResult = vbCancel Then GoTo BEFORE_EXIT
   Call ClearDisposalDoc
   
   sOffEqID = frm.gDISPOSAL_ID
   sDocStatus = frm.gDOC_STATUS
   
   If sDocStatus = CONST_DOC_STATUS_WITHDRAW_CODE Then
      Call GetResMsg(0, "เลขที่ประกาศขายนี้ไม่สามารถใช้งานได้" & "เนื่องจากเป็นสถานะยกเลิกประกาศขายทอดตลาด", , vbExclamation, MSG_TITLE_EXCLAMATION, False)
      GoTo BEFORE_EXIT
   End If
   
   'Get Disposal Document ----------------------
   mP126_DocInfo.DISPOSAL_ID = frm.gDISPOSAL_ID
   
   txtAnnounceNo.Text = frm.gDOC_NO
   txtBudgetYear.Text = frm.gBUDGET_YEAR
   txtAnnounceDate.Text = frm.gDOC_DATE
   
   ShowPopUpDisposal = True

BEFORE_EXIT:
   If Not frm Is Nothing Then Set frm = Nothing
   Exit Function
ErrHandle:
   If Not frm Is Nothing Then Set frm = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpDisposal")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpDisposal", gErrhandler.LastErrMsg
End Function

Private Function ShowPopUpP126DocNo() As Boolean
   On Error GoTo ErrHandle
   
   Dim frm As frmEMSSD07s
   Set frm = New frmEMSSD07s
   
   frm.show vbModal
   If frm.DialogResult = vbCancel Then GoTo BEFORE_EXIT
   
   mP126_DocInfo.P126_ID = frm.gP126_ID
   
   If Not LoadData Then GoTo BEFORE_EXIT
   
   Call FillDetail
   
   iMode = Ready
   dMode = Initial
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call SetDetailMode(dMode)
   
   mLock.UnlockUI
   If txtP126_DocNo.Visible And txtP126_DocNo.enabled Then
      txtP126_DocNo.SetFocus
   End If
   
   ShowPopUpP126DocNo = True

BEFORE_EXIT:
   If Not frm Is Nothing Then Set frm = Nothing
   Exit Function
ErrHandle:
   If Not frm Is Nothing Then Set frm = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpP126DocNo")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpP126DocNo", gErrhandler.LastErrMsg
End Function

Private Function ShowPopupDisposal_D() As Boolean
   On Error GoTo ErrHandle
   
   Dim ACOL As D07i_GCOL
   Dim frm As frmEMSSD07i
   Dim mCData As CgrdArray
   Dim pData(GCOL.C_COUNT) As String
   
   Set frm = New frmEMSSD07i
   Set mCData = New CgrdArray
   
   If mP126_DocInfo.DISPOSAL_ID = "" Then GoTo BEFORE_EXIT
   
   frm.in_OffDisposalID = mP126_DocInfo.DISPOSAL_ID
   frm.show vbModal
   
   If frm.DialogResult = vbCancel Then GoTo BEFORE_EXIT
   If Not frm.Get_Result(mCData) Then GoTo BEFORE_EXIT
   
   Dim i As Long
   For i = 1 To mCData.ItemCount
      'Check Duplicate
      If mCArray.FindPattern(GCOL.C_OFF_DISPOSAL_D_ID, mCData(i, D07i_GCOL.C_OFF_DISPOSAL_D_ID)) > 0 Then
         GoTo CONTINUE
      End If
      
      pData(GCOL.C_ORDER_NO) = mCData(i, D07i_GCOL.C_ORDER_NO = 0)
      
      pData(GCOL.C_OFF_EQ_TYPE_NAME) = mCData(i, D07i_GCOL.C_OFF_EQ_TYPE_NAME)
      pData(GCOL.C_OFF_EQ_MAKE_NAME) = mCData(i, D07i_GCOL.C_OFF_EQ_MAKE_NAME)
      pData(GCOL.C_ASSET_OFF_EQ_NAME) = mCData(i, D07i_GCOL.C_ASSET_OFF_EQ_NAME)
      pData(GCOL.C_OFF_EQ_NO) = mCData(i, D07i_GCOL.C_OFF_EQ_NO)
      
      pData(GCOL.C_PRICE_MIN) = Format_Number(mCData(i, D07i_GCOL.C_PRICE_MIN))
      pData(GCOL.C_PRICE_SALES) = Format_Number(mCData(i, D07i_GCOL.C_PRICE_SALES))
      
      pData(GCOL.C_QUANTITY) = mCData(i, D07i_GCOL.C_QUANTITY)
      pData(GCOL.C_CURRENT_PRICE) = mCData(i, D07i_GCOL.C_CURRENT_PRICE)
      pData(GCOL.C_LAST_SALES_PRICE) = mCData(i, D07i_GCOL.C_LAST_SALES_PRICE)
      
      pData(GCOL.C_OFF_DISPOSAL_D_ID) = mCData(i, D07i_GCOL.C_OFF_DISPOSAL_D_ID)
      pData(GCOL.C_JN5_ID) = mCData(i, D07i_GCOL.C_JN5_ID)
      pData(GCOL.C_JN5_DOC_NO) = mCData(i, D07i_GCOL.C_JN5_DOC_NO)
      pData(GCOL.C_JN5_ORG_ID) = mCData(i, D07i_GCOL.C_JN5_ORG_ID)
      pData(GCOL.C_JN5_ORG_CODE) = mCData(i, D07i_GCOL.C_JN5_ORG_CODE)
      pData(GCOL.C_JN5_ORG_SUBCODE) = mCData(i, D07i_GCOL.C_JN5_ORG_SUBCODE)
      pData(GCOL.C_JN5_ORG_NAME) = mCData(i, D07i_GCOL.C_JN5_ORG_NAME)
      pData(GCOL.C_JN5_BUDGET_TYPE) = mCData(i, D07i_GCOL.C_JN5_BUDGET_TYPE)
      pData(GCOL.C_JN5_DOC_DATE) = mCData(i, D07i_GCOL.C_JN5_DOC_DATE)
      pData(GCOL.C_JN5_BUDGET_YEAR) = mCData(i, D07i_GCOL.C_JN5_BUDGET_YEAR)
      pData(GCOL.C_JN5_FLAG_YEARLY) = mCData(i, D07i_GCOL.C_JN5_FLAG_YEARLY)
      pData(GCOL.C_JN5_D_ID) = mCData(i, D07i_GCOL.C_JN5_D_ID)
      
      pData(GCOL.C_OFF_EQ_MAKE_CODE) = mCData(i, D07i_GCOL.C_OFF_EQ_MAKE_CODE)
      
      pData(GCOL.C_OFF_EQ_TYPE_ID) = mCData(i, D07i_GCOL.C_OFF_EQ_TYPE_ID)
      pData(GCOL.C_OFF_EQ_TYPE_CODE) = mCData(i, D07i_GCOL.C_OFF_EQ_TYPE_CODE)
      pData(GCOL.C_ASSET_OFF_EQ_ID) = mCData(i, D07i_GCOL.C_ASSET_OFF_EQ_ID)
      pData(GCOL.C_ASSET_OFF_EQ_CODE) = mCData(i, D07i_GCOL.C_ASSET_OFF_EQ_CODE)
      pData(GCOL.C_OFF_EQ_ID) = mCData(i, D07i_GCOL.C_OFF_EQ_ID)
      pData(GCOL.C_OFF_EQ_PROPERTY) = mCData(i, D07i_GCOL.C_OFF_EQ_PROPERTY)
      pData(GCOL.C_OFF_EQ_MODEL) = mCData(i, D07i_GCOL.C_OFF_EQ_MODEL)
      pData(GCOL.C_OFF_EQ_SERIAL_NO) = mCData(i, D07i_GCOL.C_OFF_EQ_SERIAL_NO)
      
      pData(GCOL.C_UNIT_ID) = mCData(i, D07i_GCOL.C_UNIT_ID)
      
      pData(GCOL.C_DENY_FLAG) = "N"
      pData(GCOL.C_FIX_PRICE_FLAG) = "N"
      
      mCArray.Add pData

CONTINUE:
   Next i
   
   Call Reorder_Seq
   Call CalcAvg_PriceSales
   Call mCGridEx.Rebind

   ShowPopupDisposal_D = True

BEFORE_EXIT:
   Unload frm
   If Not mCData Is Nothing Then Set mCData = Nothing
   If Not frm Is Nothing Then Set frm = Nothing
   Exit Function
ErrHandle:
   Unload frm
   If Not mCData Is Nothing Then Set mCData = Nothing
   If Not frm Is Nothing Then Set frm = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopupDisposal_D")
   Err.Raise gErrhandler.LastErrNo, "ShowPopupDisposal_D", gErrhandler.LastErrMsg
End Function

Private Function Validate_Committe(ByRef dupIndex As Integer) As Boolean
On Error GoTo ErrHandle

   Validate_Committe = False
      
   Dim i As Integer
   Dim j As Integer
   Dim Sample As String
   For i = MD_INDEX.I_AUDIT_NAME To MD_INDEX.I_HEAD_OFF_NAME
      If cboName(i).Text <> "" Then
         Sample = cboName(i).Text
         For j = i + 1 To MD_INDEX.I_HEAD_OFF_NAME
            If cboName(j).Text <> "" Then
               If Sample = cboName(j).Text Then
                  dupIndex = j
                  GoTo BEFORE_EXIT
               End If
            End If
         Next j
      End If
   Next i
   
   Validate_Committe = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Committe")
   Err.Raise gErrhandler.LastErrNo, "Validate_Committe", gErrhandler.LastErrMsg
End Function

Private Function Validate_AnnNo() As Boolean
On Error GoTo ErrHandle

   Validate_AnnNo = False

   If Trim$(txtAnnounceNo.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "เลขที่ประกาศ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtAnnounceNo.Visible And txtAnnounceNo.enabled Then
         txtAnnounceNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   Validate_AnnNo = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_AnnNo")
   Err.Raise gErrhandler.LastErrNo, "Validate_AnnNo", gErrhandler.LastErrMsg
End Function

Private Function Validate_DocNo() As Boolean
   On Error GoTo ErrHandle

   Validate_DocNo = False

   If Trim$(txtP126_DocNo.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "เลขที่ พ.1-26"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtP126_DocNo.Visible And txtP126_DocNo.enabled Then
         txtP126_DocNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   Validate_DocNo = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_DocNo")
   Err.Raise gErrhandler.LastErrNo, "Validate_DocNo", gErrhandler.LastErrMsg
End Function

Private Function Validate_GridData() As Boolean
   On Error GoTo ErrHandle
   Dim i As Long
   Dim dblSum As Double
   Dim dblTotal As Double
   
   Validate_GridData = False
   
   If mCArray.ItemCount = 0 Then
      Call GetResMsg(0, GetMsg(Require_Data_InGrid, "รายละเอียดครุภัณฑ์"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Selected(1) = True
      If grdData.Visible And grdData.enabled Then grdData.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   dblSum = 0
   dblTotal = val(UnFormat_Number(txtTotalPrice.Text))
   For i = 1 To mCArray.ItemCount
      If val(Format_Number(mCArray(i, GCOL.C_PRICE_MIN), 2, False)) = 0 Then
         Call GetResMsg(0, "ครุภัณฑ์หมายเลข " & mCArray(i, GCOL.C_OFF_EQ_NO) & " ข้อมูลไม่ถูกต้อง" & vbNewLine & "ราคาประเมินขั้นต่ำต้องมีค่ามากกว่า 0", , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         stbDetail.Selected(1) = True
         If grdData.Visible And grdData.enabled Then grdData.SetFocus
         grdData.Row = i
         GoTo BEFORE_EXIT
      End If
   
      If val(Format_Number(mCArray(i, GCOL.C_PRICE_SALES), 2, False)) < val(Format_Number(mCArray(i, GCOL.C_PRICE_MIN), 2, False)) Then
         Call GetResMsg(0, "ครุภัณฑ์หมายเลข " & mCArray(i, GCOL.C_OFF_EQ_NO) & " ข้อมูลไม่ถูกต้อง" & vbNewLine & "ราคาขายทอดตลาดมีค่าน้อยกว่าราคาประเมินขั้นต่ำ", , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         stbDetail.Selected(1) = True
         If grdData.Visible And grdData.enabled Then grdData.SetFocus
         grdData.Row = i
         GoTo BEFORE_EXIT
      End If
      
      dblSum = dblSum + val(Format_Number(mCArray(i, GCOL.C_PRICE_SALES), 2, False))
'      If modUtil.CompareDouble(dblSum, dblTotal, GREATER) Then
'         dblSum = dblSum - val(Format_Number(mCArray(i, GCOL.C_PRICE_SALES), 2, False))
'         Call GetResMsg(0, "ครุภัณฑ์หมายเลข " & mCArray(i, GCOL.C_OFF_EQ_NO) & " ข้อมูลไม่ถูกต้อง" & vbNewLine & "ราคาขายทอดตลาดรวมมีค่ามากกว่ายอดขายรวม กรุณาปรับปรุงข้อมูล", , vbExclamation, MSG_TITLE_EXCLAMATION)
'         mLock.UnlockUI
'         stbDetail.Selected(1) = True
'         If grdData.Visible And grdData.enabled Then grdData.SetFocus
'         grdData.Row = i
'         GoTo BEFORE_EXIT
'      ElseIf (modUtil.CompareDouble(dblSum, dblTotal, LESSER)) And i = (mCArray.ItemCount) Then
'         dblSum = dblSum - val(Format_Number(mCArray(i, GCOL.C_PRICE_SALES), 2, False))
'         Call GetResMsg(0, "ครุภัณฑ์หมายเลข " & mCArray(i, GCOL.C_OFF_EQ_NO) & " ข้อมูลไม่ถูกต้อง" & vbNewLine & "ราคาขายทอดตลาดรวมมีค่าน้อยกว่ายอดขายรวม กรุณาปรับปรุงข้อมูล", , vbExclamation, MSG_TITLE_EXCLAMATION)
'         mLock.UnlockUI
'         stbDetail.Selected(1) = True
'         If grdData.Visible And grdData.enabled Then grdData.SetFocus
'         grdData.Row = i
'         GoTo BEFORE_EXIT
'      End If
   Next

   If Not modUtil.CompareDouble(dblSum, dblTotal, EQUAL) Then
      Call GetResMsg(0, "ข้อมูลไม่ถูกต้อง" & vbNewLine & "ราคาขายทอดตลาดรวมมีค่าไม่เท่ากับยอดขายรวม กรุณาปรับปรุงข้อมูล", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Selected(1) = True
      If grdData.Visible And grdData.enabled Then grdData.SetFocus
      GoTo BEFORE_EXIT
   End If

   Validate_GridData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_GridData")
   Err.Raise gErrhandler.LastErrNo, "Validate_GridData", gErrhandler.LastErrMsg
End Function

Private Function Validate_Master_Tab1() As Boolean
On Error GoTo ErrHandle

   Validate_Master_Tab1 = False

   If Trim$(txtBidderName.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ชื่อผู้ประมูลได้"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Selected(0) = True
      If txtBidderName.Visible And txtBidderName.enabled Then txtBidderName.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not modUtil.Validate_MskCardId(mskBidderCardID, True, Label20.Caption) Then
      mLock.UnlockUI
      stbDetail.Selected(0) = True
      mskBidderCardID.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(MskDate(MD_INDEX.I_BIDDER_CARD_ID_DATE).Text, False, , "วันที่ออกบัตร") Then
      mLock.UnlockUI
      stbDetail.Selected(0) = True
      If MskDate(MD_INDEX.I_BIDDER_CARD_ID_DATE).Visible And MskDate(MD_INDEX.I_BIDDER_CARD_ID_DATE).enabled Then
         MskDate(MD_INDEX.I_BIDDER_CARD_ID_DATE).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtTotalPrice.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ยอดขายรวม"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Selected(0) = True
      If txtTotalPrice.Visible And txtTotalPrice.enabled Then txtTotalPrice.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If val(UnFormat_Number(txtTotalPrice.Text)) = 0 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ยอดขายรวม", " ต้องมีค่ามากกว่า 0 "), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Selected(0) = True
      If txtTotalPrice.Visible And txtTotalPrice.enabled Then txtTotalPrice.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not CheckNumberFloating(txtTotalPrice.Text, gConstFormat_16Digit) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ยอดขายรวม", " [ตัวเลขทศนิยม 14,2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Selected(0) = True
      If txtTotalPrice.Visible And txtTotalPrice.enabled Then txtTotalPrice.SetFocus
      GoTo BEFORE_EXIT
   End If
      
   If Not Validate_Date(MskDate(1).Text, True, , "วันที่จำหน่าย") Then
      mLock.UnlockUI
      stbDetail.Selected(0) = True
      If MskDate(1).enabled Then MskDate(1).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   Validate_Master_Tab1 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Master_Tab1")
   Err.Raise gErrhandler.LastErrNo, "Validate_Master_Tab1", gErrhandler.LastErrMsg
End Function

Private Function Validate_Master_Tab2() As Boolean
On Error GoTo ErrHandle

   Validate_Master_Tab2 = False

   If Not Validate_GridData Then GoTo BEFORE_EXIT
   
   Validate_Master_Tab2 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Master_Tab2")
   Err.Raise gErrhandler.LastErrNo, "Validate_Master_Tab2", gErrhandler.LastErrMsg
End Function

Private Function Validate_Master_Tab3() As Boolean
On Error GoTo ErrHandle

   Validate_Master_Tab3 = False

   If optPay(CONST_OPT_PAY_SOME).value = True Then
      If val(txtNoteErnPercent.Text) <= 0 Then
         Call GetResMsg(0, GetMsg(Missing_Data, "ร้อยละ ต้องมีค่ามากกว่า 0 "), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         stbDetail.Selected(D07_TAB.TAB_3_NOTE) = True
         If txtNoteErnPercent.enabled Then txtNoteErnPercent.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If val(UnFormat_Number(txtNoteErnAmt.Text)) > val(UnFormat_Number(txtTotalPrice.Text)) Then
      Call GetResMsg(0, GetMsg(Invalid_Higher, "จำนวนเงินที่ชำระ", "ยอดขายรวม"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Selected(D07_TAB.TAB_3_NOTE) = True
      If txtNoteErnAmt.Visible And txtNoteErnAmt.enabled Then
         txtNoteErnAmt.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   Validate_Master_Tab3 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Master_Tab3")
   Err.Raise gErrhandler.LastErrNo, "Validate_Master_Tab3", gErrhandler.LastErrMsg
End Function

Private Function Validate_Master_Tab4() As Boolean
   On Error GoTo ErrHandle

   Dim cls As clsValidateCboOfficer
   Dim aRoleNames(MD_INDEX.I_AUDIT_NAME To MD_INDEX.I_HEAD_OFF_NAME) As String
   Dim i As Integer
   
   Validate_Master_Tab4 = False
   
   Set cls = New clsValidateCboOfficer
   
   aRoleNames(MD_INDEX.I_AUDIT_NAME) = "ผู้ตรวจทาน"
   aRoleNames(MD_INDEX.I_ACC_NAME) = "ผู้ลงบัญชีจ่าย"
   aRoleNames(MD_INDEX.I_SENDER_NAME) = "ผู้ส่งมอบ"
   aRoleNames(MD_INDEX.I_STORE_NAME) = "เจ้าหน้าที่พัสดุ"
   aRoleNames(MD_INDEX.I_HEAD_STORE_NAME) = "หัวหน้าพัสดุ"
   aRoleNames(MD_INDEX.I_APPR_NAME) = "ผู้อนุมัติ"
   aRoleNames(MD_INDEX.I_HEAD_OFF_NAME) = "หัวหน้าหน่วยงาน"
   
   For i = MD_INDEX.I_AUDIT_NAME To MD_INDEX.I_HEAD_OFF_NAME
      
      If Trim(cboName(i).Text) <> "" Or Trim(txtPosition(i).Text) <> "" Or MskDate(i).Text <> gConstMskDate Then
         If Trim(cboName(i).Text) = "" Or Trim(txtPosition(i).Text) = "" Or MskDate(i).Text = gConstMskDate Then
            Call GetResMsg(0, GetMsg(Missing_Data, aRoleNames(i)), , vbExclamation, MSG_TITLE_EXCLAMATION)
            
            mLock.UnlockUI
            stbDetail.Selected(3) = True
            If cboName(i).Text = "" Then
               If cboName(i).Visible And cboName(i).enabled Then
                  cboName(i).SetFocus
               End If
            ElseIf txtPosition(i).Text = "" Then
               If txtPosition(i).Visible And txtPosition(i).enabled Then
                  txtPosition(i).SetFocus
               End If
            ElseIf MskDate(i).Text = gConstMskDate Then
               If MskDate(i).Visible And MskDate(i).enabled Then
                  MskDate(i).SetFocus
               End If
            End If
            GoTo BEFORE_EXIT
         End If
      End If
      
      If MskDate(i) <> gConstMskDate Then
         If Not Validate_Date_MaskEd(MskDate(i), "วันที่", False) Then
            mLock.UnlockUI
            stbDetail.Selected(3) = True
            mLock.UnlockUI
            If MskDate(i).Visible And MskDate(i).enabled Then
               MskDate(i).SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      End If
      
      cls.AddCombo cboName(i)
   Next i
   
   Dim indexOfDuplicate As Integer
   If Not Validate_Committe(indexOfDuplicate) Then
      mLock.UnlockUI
      stbDetail.Selected(3) = True
      Call GetResMsg(0, GetMsg(Duplicate_Data, aRoleNames(indexOfDuplicate)), , vbExclamation, MSG_TITLE_EXCLAMATION)
      If cboName(indexOfDuplicate).Visible And cboName(indexOfDuplicate).enabled Then
         cboName(indexOfDuplicate).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not cls.Validate Then
      Validate_Master_Tab4 = False
      GoTo BEFORE_EXIT
   End If
   
   Validate_Master_Tab4 = True

BEFORE_EXIT:
   If Not cls Is Nothing Then Set cls = Nothing
   Exit Function
ErrHandle:
   If Not cls Is Nothing Then Set cls = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Master_Tab4")
   Err.Raise gErrhandler.LastErrNo, "Validate_Master_Tab4", gErrhandler.LastErrMsg
End Function

Private Function Validate_Master() As Boolean
   On Error GoTo ErrHandle
   Dim sTemp As String
   Dim sTempDate1 As String
   Dim sTempDate2 As String
   Dim sTempDisDate As String
   Dim sTempBefDate As String

   Validate_Master = False

   If Not Validate_DocNo Then GoTo BEFORE_EXIT
   
   If MskDate(0).Text = gConstMskDate Then
      Call GetResMsg(0, GetMsg(Missing_Data, "วันที่ พ.1-26"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If MskDate(0).enabled Then MskDate(0).SetFocus
      GoTo BEFORE_EXIT
   Else
      If Not Validate_Date_MaskEd(MskDate(0), "วันที่ พ.1-26", True) Then
         mLock.UnlockUI
         If MskDate(0).enabled Then MskDate(0).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not Validate_AnnNo Then GoTo BEFORE_EXIT
   
   If txtAnnounceDate.Text = "" Then
      Call GetResMsg(0, "เลขที่ประกาศ " & txtAnnounceNo.Text & " ยังไม่ระบุข้อมูลวันที่ปิดประกาศ", , _
         vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      GoTo BEFORE_EXIT
   Else
      sTempDisDate = Replace(DateDMY2YMD(MskDate(0).Text), "-", "")
      sTempBefDate = Replace(DateDMY2YMD(txtAnnounceDate.Text), "-", "")
      If val(sTempBefDate) > val(sTempDisDate) Then
         Call GetResMsg(0, "วันที่ พ.1-26 ต้องไม่น้อยกว่าวันที่ปิดประกาศ ", , _
            vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If MskDate(0).enabled Then MskDate(0).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not Validate_Master_Tab1 Then GoTo BEFORE_EXIT
   If Not Validate_Master_Tab2 Then GoTo BEFORE_EXIT
   If Not Validate_Master_Tab3 Then GoTo BEFORE_EXIT
   If Not Validate_Master_Tab4 Then GoTo BEFORE_EXIT

   Validate_Master = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Master")
   Err.Raise gErrhandler.LastErrNo, "Validate_Master", gErrhandler.LastErrMsg
End Function

Private Function getDenyFlag() As String
   If chkDenyAll_Flag.value = 0 Then
      getDenyFlag = "N"
   Else
      getDenyFlag = "Y"
   End If
End Function

Private Function getPayType() As String
   On Error GoTo ErrHandle
   
   If optPay.Item(CONST_OPT_PAY_FULL).value Then
      getPayType = CONST_CODE_PAY_FULL
   Else
      getPayType = CONST_CODE_PAY_SOME
   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "getPayType")
   Err.Raise gErrhandler.LastErrNo, "getPayType", gErrhandler.LastErrMsg
End Function

Private Function initF126() As clsF126
   On Error GoTo ErrHandle
      Dim lngSin As Long
      Dim lngSout As Long
      Dim lngRowCount As Long
      Dim mServiceName As String
      Dim sMskDate As String
 
      Dim i As Long

      Dim sData As clsF126
      Dim detail As clsF126Detail
      Set sData = New clsF126
      Set detail = New clsF126Detail
      Dim cls As clsPipeData
      Dim pData() As String
   
      Call sData.Initialize
      
      mServiceName = "E13_GetOffDisposalP126"
   
      '*********************** LOAD DATA FOR PRINT ****************************'
      lngSin = gSaSc.SASDAlloc
      If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
      If Not SASDAddVar(gSaSc, lngSin, "SERVICE_OPTION", gConst_EXACTLY_METHOD_ID) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, lngSin, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
      
      If mP126_DocInfo.P126_ID <> "" Then
         If Not SASDAddVar(gSaSc, lngSin, "OFF_P126_ID", mP126_DocInfo.P126_ID) Then GoTo BEFORE_EXIT
      ElseIf mP126_DocInfo.P126_DOC_NO <> "" Then
         If Not SASDAddVar(gSaSc, lngSin, "P126_DOC_NO", mP126_DocInfo.P126_DOC_NO) Then GoTo BEFORE_EXIT
      Else
         Call MsgBox("Coding << BUG >> OFF_P126_ID && P126_DOC_NO are gone", vbCritical, MSG_TITLE_CRITICAL)
         GoTo BEFORE_EXIT
      End If
      
      If Not SASDAddVar(gSaSc, lngSin, "DISPOSAL_METHOD_ID", gConstDISPOSAL_METHOD_ID_1) Then GoTo BEFORE_EXIT
      
      If Not CallService(gSaSc, mServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Add_Data_Fail) Then GoTo BEFORE_EXIT
      ' ทำไว้เพราะ Service ส่งข้อความ PUT_THAI_MSG เป็นข้อความเต็ม
      ' ทำให้ข้อความไม่สามารถมา CONCAT กับข้อความในฟังก์ชัน SASDShow_Return_Get ได้
      ' เลยเอาไว้แสดงข้อความ "ไม่พบข้อมูล" อย่างเดียว
      If SASDGetValue(gSaSc, lngSout, "RET_CODE") = RET_DATA_NOT_FOUND Then
         If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT
      Else
         If Not SASDShow_Return_None(gSaSc, lngSout) Then GoTo BEFORE_EXIT
      End If
   
      sData.setIsShowMoney = True
      sData.setDocNo = gSaSc.SASDGetValue(lngSout, "P126_DOC_NO")
      sData.setDocType = CONST_DOCTYPE_ITEM
      sData.setF104No = ""
      sData.setF104Date = ""
      sData.setF128No = ""
      sData.setF128Date = ""
   
      sData.setOtherDocNo = gSaSc.SASDGetValue(lngSout, "DOC_NO")
      sData.setOtherDocDate = gSaSc.SASDGetValue(lngSout, "DOC_DATE")
   
      sData.setOldOrgName = ""
      sData.setOldOrgCode = ""
   
      sData.setSendDocNo = ""
      sData.setSendDocDate = ""
   
      sData.setOldOrgName = gUser.Org_Name
      sData.setOldOrgCode = gUser.Org_Code
      sData.setNewOrgName = gSaSc.SASDGetValue(lngSout, "BIDDER_NAME")
      sData.setNewOrgCode = ""
   
      sData.setSupplierName = ""
      sData.setPaymentPeriod = ""
      sData.setDocDate = gSaSc.SASDGetValue(lngSout, "P126_DOC_DATE")
   
      sData.setAuditName = gSaSc.SASDGetValue(lngSout, "P126_AUDIT_NAME")
      sData.setApprName = gSaSc.SASDGetValue(lngSout, "P126_APPR_NAME")
      sData.setAccName = gSaSc.SASDGetValue(lngSout, "P126_ACC_NAME")
      sData.setStoreName = gSaSc.SASDGetValue(lngSout, "P126_STORE_NAME")
      sData.setApprDate = gSaSc.SASDGetValue(lngSout, "P126_APPR_DATE")
   
      sData.setAccDate = gSaSc.SASDGetValue(lngSout, "P126_ACC_DATE")
   
      sData.setStoreDate = gSaSc.SASDGetValue(lngSout, "P126_STORE_DATE")
   
      sData.setSenderDate = gSaSc.SASDGetValue(lngSout, "P126_SENDER_DATE")
      sData.setSenderName = gSaSc.SASDGetValue(lngSout, "P126_SENDER_NAME")
   
      sData.setHeadStoreName = gSaSc.SASDGetValue(lngSout, "P126_HEAD_STORE_NAME")
      sData.setHeadStoredate = gSaSc.SASDGetValue(lngSout, "P126_HEAD_STORE_DATE")
   
      sData.setHeadOffName = gSaSc.SASDGetValue(lngSout, "P126_HEAD_OFF_NAME")
      sData.setHeadOffPos = gSaSc.SASDGetValue(lngSout, "P126_HEAD_OFF_POS")
   
       lngRowCount = val(SASDGetValue(gSaSc, lngSout, ROW_COUNT))
      If lngRowCount = 0 Then GoTo BEFORE_EXIT
   
      ReDim pData(GCOL.C_COUNT) As String
      Set cls = New clsPipeData
      
      With cls
   
         If Not .init(gSaSc, ColumnPipe, lngRowCount, GCOL.C_COUNT, lngSout) Then GoTo BEFORE_EXIT
         
         Call .SetValue(GCOL.C_OFF_DISPOSAL_D_ID, "OFF_DISPOSAL_D_ID")
         Call .SetValue(GCOL.C_JN5_ID, "JN5_ID")
         Call .SetValue(GCOL.C_JN5_ORG_ID, "JN5_ORG_ID")
         Call .SetValue(GCOL.C_JN5_ORG_CODE, "JN5_ORG_CODE")
         Call .SetValue(GCOL.C_JN5_ORG_SUBCODE, "JN5_ORG_SUBCODE")
         Call .SetValue(GCOL.C_JN5_ORG_NAME, "JN5_ORG_NAME")
         Call .SetValue(GCOL.C_JN5_BUDGET_TYPE, "JN5_BUDGET_TYPE")
         Call .SetValue(GCOL.C_JN5_DOC_NO, "JN5_DOC_NO")
         Call .SetValue(GCOL.C_JN5_DOC_DATE, "JN5_DOC_DATE")
         Call .SetValue(GCOL.C_JN5_BUDGET_YEAR, "JN5_BUDGET_YEAR")
         Call .SetValue(GCOL.C_JN5_FLAG_YEARLY, "JN5_FLAG_YEARLY")
         Call .SetValue(GCOL.C_JN5_D_ID, "JN5_D_ID")
         Call .SetValue(GCOL.C_OFF_EQ_TYPE_ID, "OFF_EQ_TYPE_ID")
         Call .SetValue(GCOL.C_OFF_EQ_TYPE_CODE, "OFF_EQ_TYPE_CODE")
         Call .SetValue(GCOL.C_OFF_EQ_TYPE_NAME, "OFF_EQ_TYPE_NAME")
         Call .SetValue(GCOL.C_ASSET_OFF_EQ_ID, "ASSET_OFF_EQ_ID")
         Call .SetValue(GCOL.C_ASSET_OFF_EQ_CODE, "ASSET_OFF_EQ_CODE")
         Call .SetValue(GCOL.C_ASSET_OFF_EQ_NAME, "ASSET_OFF_EQ_NAME")
         Call .SetValue(GCOL.C_OFF_EQ_ID, "OFF_EQ_ID")
         Call .SetValue(GCOL.C_OFF_EQ_NO, "OFF_EQ_NO")
         Call .SetValue(GCOL.C_OFF_EQ_PROPERTY, "OFF_EQ_PROPERTY")
         Call .SetValue(GCOL.C_OFF_EQ_MODEL, "OFF_EQ_MODEL")
         Call .SetValue(GCOL.C_OFF_EQ_SERIAL_NO, "OFF_EQ_SERIAL_NO")
         Call .SetValue(GCOL.C_UNIT_ID, "UNIT_ID")
         Call .SetValue(GCOL.C_UNIT_CODE, "UNIT_CODE")
         Call .SetValue(GCOL.C_UNIT_SHORT_NAME, "UNIT_SHORT_NAME")
         Call .SetValue(GCOL.C_OFF_EQ_MAKE_ID, "OFF_EQ_MAKE_ID")
         Call .SetValue(GCOL.C_OFF_EQ_MAKE_CODE, "OFF_EQ_MAKE_CODE")
         Call .SetValue(GCOL.C_OFF_EQ_MAKE_NAME, "OFF_EQ_MAKE_NAME")
         Call .SetValue(GCOL.C_UNIT_PRICE, "UNIT_PRICE")
         Call .SetValue(GCOL.C_QUANTITY, "QUANTITY")
         Call .SetValue(GCOL.C_LAST_SALES_PRICE, "LAST_SALES_PRICE")
         Call .SetValue(GCOL.C_CURRENT_PRICE, "CURRENT_PRICE")
         Call .SetValue(GCOL.C_PRICE_MIN, "PRICE_MIN")
         Call .SetValue(GCOL.C_PRICE_SALES, "PRICE_SALES")
         Call .SetValue(GCOL.C_REMARK, "REMARK")
         Call .SetValue(GCOL.C_P126_CUT_DEPREC_ID, "P126_CUT_DEPREC_ID")
         Call .SetValue(GCOL.C_CANCEL_ANN_FLAG_D, "CANCEL_ANN_FLAG_D")
         Call .SetValue(GCOL.C_CANCEL_ANN_REASON_D, "CANCEL_ANN_REASON_D")
         Call .SetValue(GCOL.C_FIX_PRICE_FLAG, "FIX_PRICE_FLAG")
         Call .SetValue(GCOL.C_DENY_FLAG, "DENY_FLAG")
   
         For i = 1 To lngRowCount
            Set detail = New clsF126Detail
            detail.setUnit = .GetValue(GCOL.C_UNIT_SHORT_NAME)
            detail.setMakeCode = .GetValue(GCOL.C_OFF_EQ_MAKE_CODE)
            detail.setDOHCode = .GetValue(GCOL.C_OFF_EQ_NO)
            detail.setDetail = .GetValue(GCOL.C_ASSET_OFF_EQ_NAME)
            detail.setAmount = Format_Number(.GetValue(GCOL.C_PRICE_SALES), 2, True)
            detail.setItemCount = Format_Number(.GetValue(GCOL.C_QUANTITY), 0, True)
            Call sData.AddDetail(detail)
         Next i
      End With

   
      Set initF126 = sData
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initF126")
   Err.Raise gErrhandler.LastErrNo, "initF126", gErrhandler.LastErrMsg
End Function

Private Sub initOffDisposal(ByRef sDataNoteHeader As clsDisposal, ByRef sCode As String)
   On Error GoTo ErrHandle
   Dim lngSin As Long
   Dim lngSout As Long
   Dim sServiceName As String
   Dim sMskDate As String

   Dim lngRowCount As Long
   Dim cls As clsPipeData
   Dim pData() As String

   lngSin = gSaSc.SASDAlloc
   sServiceName = "E13_GetOffDisposalP126"
   
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, "SERVICE_OPTION", gConst_EXACTLY_METHOD_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   
   If mP126_DocInfo.P126_ID <> "" Then
      If Not SASDAddVar(gSaSc, lngSin, "OFF_P126_ID", mP126_DocInfo.P126_ID) Then GoTo BEFORE_EXIT
   ElseIf mP126_DocInfo.P126_DOC_NO <> "" Then
      If Not SASDAddVar(gSaSc, lngSin, "P126_DOC_NO", mP126_DocInfo.P126_DOC_NO) Then GoTo BEFORE_EXIT
   Else
      Call MsgBox("Coding << BUG >> OFF_P126_ID && P126_DOC_NO are gone", vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSaSc, lngSin, "DISPOSAL_METHOD_ID", gConstDISPOSAL_METHOD_ID_1) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Add_Data_Fail) Then GoTo BEFORE_EXIT
   ' ทำไว้เพราะ Service ส่งข้อความ PUT_THAI_MSG เป็นข้อความเต็ม
   ' ทำให้ข้อความไม่สามารถมา CONCAT กับข้อความในฟังก์ชัน SASDShow_Return_Get ได้
   ' เลยเอาไว้แสดงข้อความ "ไม่พบข้อมูล" อย่างเดียว
   If SASDGetValue(gSaSc, lngSout, "RET_CODE") = RET_DATA_NOT_FOUND Then
      If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   Else
      If Not SASDShow_Return_None(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   End If
   
      sDataNoteHeader.NOTE_AT = gSaSc.SASDGetValue(lngSout, "NOTE_WRITE_AT")
      sDataNoteHeader.NOTE_DATE = Trim(gSaSc.SASDGetValue(lngSout, "NOTE_WRITE_DATE"))
      sMskDate = sDataNoteHeader.NOTE_DATE
      If sMskDate <> "" Then
         sDataNoteHeader.NOTE_DAY = val(Mid$(sDataNoteHeader.NOTE_DATE, 9, 2))
         sDataNoteHeader.NOTE_MONTH = LongMonthTH(val(Mid$(sDataNoteHeader.NOTE_DATE, 6, 2)))
         sDataNoteHeader.NOTE_YEAR = val(left$(sDataNoteHeader.NOTE_DATE, 4)) + 543
         sDataNoteHeader.NOTE_DATE = ThaiDate(sMskDate, True)
      End If
   
      sDataNoteHeader.BIDER_NAME = gSaSc.SASDGetValue(lngSout, "BIDDER_NAME")
      sDataNoteHeader.BIDER_NO = gSaSc.SASDGetValue(lngSout, "BIDDER_NO")
      sDataNoteHeader.BIDER_MOO = gSaSc.SASDGetValue(lngSout, "BIDDER_MOO")
      sDataNoteHeader.BIDER_ROAD = gSaSc.SASDGetValue(lngSout, "BIDDER_ROAD")
   
      sDataNoteHeader.BIDER_TUMBON = gSaSc.SASDGetValue(lngSout, "BIDDER_TUMBON")
      sDataNoteHeader.BIDER_AMPHUR = gSaSc.SASDGetValue(lngSout, "BIDDER_AMPHUR")
      sDataNoteHeader.BIDER_PROVINCE = gSaSc.SASDGetValue(lngSout, "BIDDER_PROVINCE")
   
      sDataNoteHeader.BIDER_CARD_ID = gSaSc.SASDGetValue(lngSout, "BIDDER_CARD_ID")
      sDataNoteHeader.BIDER_CARD_ID_DATE = gSaSc.SASDGetValue(lngSout, "BIDDER_CARD_ISSUE_DATE")
      sMskDate = sDataNoteHeader.BIDER_CARD_ID_DATE
      If sMskDate <> "" Then
         sDataNoteHeader.BIDER_CARD_ID_DATE = val(Mid$(sDataNoteHeader.BIDER_CARD_ID_DATE, 9, 2)) & " " & ShortMonthTH(val(Mid$(sDataNoteHeader.BIDER_CARD_ID_DATE, 6, 2))) & " " & val(left$(sDataNoteHeader.BIDER_CARD_ID_DATE, 4)) + 543
      End If
      '   sDataNoteHeader.BIDER_CARD_ID_EX_DATE = gSASc.SASDGetValue(lngSout, "BIDDER_CARD_ISSUE_DATE")
   
      sDataNoteHeader.PERCENT = Format_Number(Trim$(gSaSc.SASDGetValue(lngSout, "NOTE_ERN_PERCENT")), 0, False)
   
      sDataNoteHeader.COMMITTEE_SALES1 = gSaSc.SASDGetValue(lngSout, "COMMITTEE_SALES1")
      sDataNoteHeader.COMMITTEE_SALES2 = gSaSc.SASDGetValue(lngSout, "COMMITTEE_SALES2")
      sDataNoteHeader.COMMITTEE_SALES3 = gSaSc.SASDGetValue(lngSout, "COMMITTEE_SALES3")
      If Trim(gSaSc.SASDGetValue(lngSout, "NOTE_PAY_TYPE")) = CONST_CODE_PAY_FULL Then
         sDataNoteHeader.AMT1 = Format_Number(Trim$(gSaSc.SASDGetValue(lngSout, "TOTAL_PRICE")), 2, True)
         sDataNoteHeader.AMT1_TH = modUtil.ConvertBathtoString(val(gSaSc.SASDGetValue(lngSout, "TOTAL_PRICE")))
         sDataNoteHeader.AMT2 = "-"
         sDataNoteHeader.AMT2_TH = "-"
         sDataNoteHeader.AMT3 = "-"
         sDataNoteHeader.AMT3_TH = "-"
      Else
         sDataNoteHeader.AMT1 = "-"
         sDataNoteHeader.AMT1_TH = "-"
         sDataNoteHeader.AMT2 = Format_Number(Trim$(gSaSc.SASDGetValue(lngSout, "NOTE_ERN_AMT")), 2, True)
         sDataNoteHeader.AMT2_TH = modUtil.ConvertBathtoString(val(gSaSc.SASDGetValue(lngSout, "NOTE_ERN_AMT")))
         sDataNoteHeader.AMT3 = Format_Number(Trim$(gSaSc.SASDGetValue(lngSout, "NOTE_REMAIN_AMT")), 2, True)
         sDataNoteHeader.AMT3_TH = modUtil.ConvertBathtoString(val(gSaSc.SASDGetValue(lngSout, "NOTE_REMAIN_AMT")))
      End If

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Sub
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Sub

Private Sub cmdCancelOffEqStatus_Click()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   Dim blnNotEditData As Boolean
   Dim sDocNo As String
   Dim ErrCode As Long
   
   If MsgBox("ต้องการยกเลิกปรับปรุงทะเบียน หรือไม่?", _
      vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   
   sDocNo = mP126_DocInfo.P126_DOC_NO
   
   If Not CancelOffEqStatus() Then GoTo BEFORE_EXIT
   If Not LoadData() Then GoTo BEFORE_EXIT
   
   iMode = Ready
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)

   mLock.UnlockUI
   If txtP126_DocNo.Visible And txtP126_DocNo.enabled Then
      txtP126_DocNo.SetFocus
   End If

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

Private Sub cmdFindAnnounce_Click()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call ShowPopUpDisposal
   mLock.UnlockUI
   If txtAnnounceNo.Visible And txtAnnounceNo.enabled Then
      txtAnnounceNo.SetFocus
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFindDisposal_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFindDocno_Click()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call ShowPopUpP126DocNo
   
   mLock.UnlockUI
   If txtP126_DocNo.Visible And txtP126_DocNo.enabled Then
      txtP126_DocNo.SetFocus
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFindDocNo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Activate()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Call Refresh_Tab_Control(Me)
   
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

Private Sub Form_Load()
   On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.lockUI Then
      Exit Sub
   End If
   Dim i As Integer
   
   '!!! Must Call ControlPermission Before InitForm_Stype !!!
   Call ControlPermission
   Call InitForm_Style(Me, True, True)
   
   Call InitGrid
   Call InitTab
   Call InitUI
   Call InitCommitteeCombo
   
   stbDetail.Visible = True
   stbDetail.Selected(0) = True
   Call DisplayTab(TAB_1_BIDDER)
   
   iMode = Initial
   dMode = Initial
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call SetDetailMode(dMode)
   lblStatus.Caption = ""

   For i = 0 To cmdDate.count - 1
      cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
   Next
   
   If Not modCombo.LoadDataCboProvince(cboProvince, mConPrv(), True) Then GoTo BEFORE_EXIT
   
   ReDim mRoleCode(MD_INDEX.I_AUDIT_NAME To MD_INDEX.I_HEAD_OFF_NAME) As String
   mRoleCode(MD_INDEX.I_AUDIT_NAME) = "AUDIT"
   mRoleCode(MD_INDEX.I_ACC_NAME) = "ACC"
   mRoleCode(MD_INDEX.I_SENDER_NAME) = "SENDER"
   mRoleCode(MD_INDEX.I_STORE_NAME) = "STORE"
   mRoleCode(MD_INDEX.I_HEAD_STORE_NAME) = "HEAD_STORE"
   mRoleCode(MD_INDEX.I_APPR_NAME) = "APPR"
   mRoleCode(MD_INDEX.I_HEAD_OFF_NAME) = "HEAD_OFF"
   
   Call ClearScreen(True, True)
   Call ClearGrid
   Call ClearDetail
   
   mLock.UnlockUI
   If txtP126_DocNo.Visible And txtP126_DocNo.enabled Then
      txtP126_DocNo.SetFocus
   End If
   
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
   
   If Not mLock Is Nothing Then Set mLock = Nothing
   If Not mCArray Is Nothing Then Set mCArray = Nothing
   If Not mCGridEx Is Nothing Then Set mCGridEx = Nothing
   If Not frmEMSSD07 Is Nothing Then Set frmEMSSD07 = Nothing
   
   RaiseEvent UnloadForm

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskDate_Change(Index As Integer)
   On Error GoTo ErrHandle
   Dim i As Long

   If Index = MD_INDEX.I_AUDIT_NAME Then
      If Not Validate_Date(MskDate(Index).Text, , , , False, False) Then
         GoTo BEFORE_EXIT
      Else
         For i = MD_INDEX.I_ACC_NAME To MD_INDEX.I_HEAD_OFF_NAME
            If cboName(i).Text = "" Then GoTo CONTINUE
            If MskDate(i).Text = gConstMskDate Then
               MskDate(i).Text = MskDate(Index).Text
            End If
CONTINUE:
         Next i
      End If
   End If
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboName_Change(Index As Integer)
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   txtPosition(Index).Text = cboName(Index).Text2
   Call SetCommitDate(cboName(Index), Index)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboName_Click(Index As Integer)
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   txtPosition(Index).Text = cboName(Index).Text2
   Call SetCommitDate(cboName(Index), Index)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkFixPrice_Click()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If chkFixPrice.value = vbChecked Then
      txtPriceSale.Locked = False
   Else
      txtPriceSale.Locked = True
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkSpecPrice_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAddDetail_Click()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   'Validate Disposal Document
   If Len(mP126_DocInfo.DISPOSAL_ID) = 0 Then
      If Len(txtAnnounceNo.Text) = 0 Then
         Call MsgBox("กรุณาเลือกเลขที่ประกาศ", vbOKOnly, MSG_TITLE_QUESTION)
         mLock.UnlockUI
         If txtAnnounceNo.enabled Then txtAnnounceNo.SetFocus
         GoTo BEFORE_EXIT
      End If
      If Not LoadData_DisPosal() Then
         mLock.UnlockUI
         If txtAnnounceNo.enabled Then txtAnnounceNo.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   Call ShowPopupDisposal_D
   
   dMode = Ready
   Call SetDetailMode(dMode)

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

Private Sub cmdAdd_Click()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Call ClearScreen(True, True)
   Call ClearGrid
   Call ClearDetail
   
   iMode = Add
   dMode = Ready
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call SetDetailMode(dMode)
   
   stbDetail.Selected(0) = True
   Call DisplayTab(TAB_1_BIDDER)
   
   optPay(CONST_OPT_PAY_FULL).value = True
   mLock.UnlockUI
   Call optpay_Click(CONST_OPT_PAY_FULL)
   
   lblStatus.Caption = ""
   If txtP126_DocNo.Visible And txtP126_DocNo.enabled Then
      txtP126_DocNo.SetFocus
   End If
   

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

Private Sub cmdNotCancelP126_Click()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Dim ErrCode As Long
   Dim blnNotEditData As Boolean
   
   If MsgBox(GetMsg(Confirmation, "ไม่ยกเลิก พ.1-26 "), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CancelOffDisposaP126(T_NOT_CANCEL) Then GoTo BEFORE_EXIT
   If Not LoadData() Then GoTo BEFORE_EXIT
   
   iMode = Ready
   dMode = Initial
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call SetDetailMode(dMode)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelOffDispAccN_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancelP126_Click()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Dim ErrCode As Long
   Dim blnNotEditData As Boolean
   
   If MsgBox(GetMsg(Confirmation, "ยกเลิก พ.1-26 "), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CancelOffDisposaP126(T_CANCEL) Then GoTo BEFORE_EXIT
   If Not LoadData() Then GoTo BEFORE_EXIT
   
   iMode = Ready
   dMode = Initial
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call SetDetailMode(dMode)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelOffDispAccY_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancelSendACC_Click()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Dim blnNotEditData As Boolean
   Dim ErrCode As Long
   
   If MsgBox(GetMsg(Confirmation, "ยกเลิกส่งการเงิน "), vbYesNo + vbQuestion, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   If Not ApprOffDispAcc(SEND_CANCEL) Then GoTo BEFORE_EXIT
   If Not LoadData() Then GoTo BEFORE_EXIT
   
   iMode = Ready
   dMode = Initial
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call SetDetailMode(dMode)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelSendPay_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancel_Click()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Dim blnEdit As Boolean

   If iMode = Add Then
      iMode = Initial
      dMode = Initial
      
      Call ClearScreen(True, True)
      Call ClearDetail
      Call ClearGrid
   ElseIf iMode = Edit Then
      iMode = Ready
      dMode = Initial
      
      Call ClearScreen(False, True)
      
      If Not LoadData() Then GoTo BEFORE_EXIT
      Call FillDetail
   End If
   
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call SetDetailMode(dMode)
   
   mLock.UnlockUI
   If txtP126_DocNo.Visible And txtP126_DocNo.enabled Then
      txtP126_DocNo.SetFocus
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

Private Sub cmdApprOffEqStatus_Click()
   On Error GoTo ErrHandle
   Dim blnNotEditData As Boolean
   Dim sDocNo As String
   Dim ErrCode As Long
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If MsgBox("ต้องการปรับปรุงทะเบียน หรือไม่?", vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   
   If Not ApprOffEqStatus() Then GoTo BEFORE_EXIT
   If Not LoadData() Then GoTo BEFORE_EXIT
   
   iMode = Ready
   dMode = Initial
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call SetDetailMode(dMode)
   
   mLock.UnlockUI
   If txtP126_DocNo.Visible And txtP126_DocNo.enabled Then
      txtP126_DocNo.SetFocus
   End If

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
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Call ClickCalendar(MskDate(Index))
   
   mLock.UnlockUI
   If MskDate(Index).Visible And MskDate(Index).enabled Then
      MskDate(Index).SetFocus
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

Private Sub cmdDeleteDetail_Click()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Dim iRow As Long: iRow = grdData.RowIndex(grdData.Row)
   Dim sOffEqNo As String
   Dim i As Long
   
   If grdData.Row <= 0 Then GoTo BEFORE_EXIT
   If mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   
   sOffEqNo = mCArray(iRow, GCOL.C_OFF_EQ_NO)
   If MsgBox(GetMsg(Delete_Data_Confirm, "ครุภัณฑ์สำนักงานหมายเลข " & sOffEqNo & " "), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   
   Call mCArray.Remove(grdData.RowIndex(grdData.Row))
   
   Call Reorder_Seq
   Call CalcAvg_PriceSales
   
   mCGridEx.Rebind
   
   dMode = Ready
   Call SetDetailMode(dMode)
   Call FillDetail
         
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

Private Sub cmdDelete_Click()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If MsgBox(GetMsg(Delete_Data_Confirm, TITLE_NAME), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then GoTo BEFORE_EXIT

   If Not DeleteData Then GoTo BEFORE_EXIT
   
   Call ClearScreen(True, True)
   Call ClearGrid
   Call ClearDetail
   
   iMode = Initial
   dMode = Initial
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call SetDetailMode(dMode)

   mLock.UnlockUI
   If txtP126_DocNo.Visible And txtP126_DocNo.enabled Then
      txtP126_DocNo.SetFocus
   End If
   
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

Private Sub cmdEditDetail_Click()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Call UpdateDetailData
   Call FillDetail

   dMode = Ready
   Call SetDetailMode(dMode)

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

Private Sub cmdEdit_Click()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   iMode = Edit
   dMode = Ready
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call SetDetailMode(dMode)
   
   mLock.UnlockUI
   If txtP126_DocNo.Visible And txtP126_DocNo.enabled Then
      txtP126_DocNo.SetFocus
   End If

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

Private Sub cmdPrint_Click()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
      Dim mVSP As SVSP
      Dim sData As clsF126
      Dim mReport As ClsRptEMSFD07
      Set mReport = New ClsRptEMSFD07
      Set sData = initF126
   
      mReport.C_FORM_NUMBER = "EMSSD07"
   
      Load frmPreview
      Set mVSP = frmPreview.mSVSP
      Set mReport.SetVsp = mVSP
      Set mReport.SetF126 = sData
   
      If mReport.ShowData Then
         Call Openform_Child(frmPreview, frmMain.hwnd, True)
      End If
      Set mVSP = Nothing
      Set mReport = Nothing
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrintMin_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPrintPayout_Click()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

      Dim mVSP As SVSP
      Dim sDataDisposal As clsDisposal
      Dim mReport As ClsRptEMSFD07_1
      Set mReport = New ClsRptEMSFD07_1
   
      Set sDataDisposal = New clsDisposal
   
      Call initOffDisposal(sDataDisposal, mP126_DocInfo.P126_ID)
   
      mReport.C_FORM_NUMBER = "EMSFD07_1"
   
      Load frmPreview
      Set mVSP = frmPreview.mSVSP
      Set mReport.SetVsp = mVSP
      Set mReport.SetNoteHeader = sDataDisposal
      If mReport.ShowData Then
         Call Openform_Child(frmPreview, frmMain.hwnd, True)
      End If
      Set mVSP = Nothing
      Set mReport = Nothing

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrintMin_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSave_Click()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Dim sDocNo As String
   
   If Not Validate_Master Then GoTo BEFORE_EXIT
   sDocNo = Trim$(txtP126_DocNo.Text)
   Call CalcAvg_PriceSales

   If iMode = Add Then
      If Not InsertData Then GoTo BEFORE_EXIT
   ElseIf iMode = Edit Then
      If Not UpdateData Then GoTo BEFORE_EXIT
   End If

   If Not LoadData() Then GoTo BEFORE_EXIT
   Call FillDetail
   
   iMode = Ready
   dMode = Initial
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call SetDetailMode(dMode)
   
   mLock.UnlockUI
   If txtP126_DocNo.Visible And txtP126_DocNo.enabled Then
      txtP126_DocNo.SetFocus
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

Private Sub cmdSearch_Click()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Call ShowPopUpP126DocNo
   
   mLock.UnlockUI
   If txtP126_DocNo.Visible And txtP126_DocNo.enabled Then
      txtP126_DocNo.SetFocus
   End If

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

Private Sub cmdSendACC_Click()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Dim blnNotEditData As Boolean
   Dim ErrCode As Long
   
   If MsgBox(GetMsg(Confirmation, "ส่งการเงิน "), vbYesNo + vbQuestion, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   If Not ApprOffDispAcc(SEND_CONFIRM) Then GoTo BEFORE_EXIT
   If Not LoadData() Then GoTo BEFORE_EXIT
   
   iMode = Ready
   dMode = Initial
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call SetDetailMode(dMode)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSendPay_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call FillDetail

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskBidderCardID_GotFocus()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call SetHighLightMaskEdBox(mskBidderCardID)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskBidderCardID_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_GotFocus(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call SetHighLightMaskEdBox(MskDate(Index))
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optpay_Click(Index As Integer)
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Call OnOptType_Click(Index)

   Select Case Index
      Case CONST_OPT_PAY_FULL
         txtNoteErnPercent.Text = ""
         txtNoteErnAmt.Text = txtTotalPrice.Text
         txtNoteRemainAmt.Text = ""
         
         mLock.UnlockUI
         If txtNoteErnAmt.Visible And txtNoteErnAmt.enabled Then
            txtNoteErnAmt.SetFocus
         End If
      Case CONST_OPT_PAY_SOME
         txtNoteErnPercent.Text = 0
         txtNoteErnAmt.Text = 0
         txtNoteRemainAmt.Text = txtTotalPrice.Text
      
         mLock.UnlockUI
         If txtNoteErnPercent.Visible And txtNoteErnPercent.enabled Then
            txtNoteErnPercent.SetFocus
         End If
      Case Else
         
         txtNoteErnPercent.Text = ""
         txtNoteErnAmt.Text = ""
         txtNoteRemainAmt.Text = ""

   End Select
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "optpay_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub stbDetail_Click(Index As Integer)
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call DisplayTab(Index)
   If Index = TAB_2_OFF_EQ Then
      Call mCGridEx.Rebind
      Call FillDetail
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

Private Sub txtAnnounceNo_Change()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Call ClearDisposalDoc

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAnnounceNo_KeyDown(KeyCode As Integer, Shift As Integer)
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If Not (iMode = Add Or iMode = Edit) Then GoTo BEFORE_EXIT
   If Not KeyCode = vbKeyReturn Then GoTo BEFORE_EXIT
   
   If Not Validate_AnnNo() Then GoTo BEFORE_EXIT
   If Not LoadData_DisPosal() Then GoTo BEFORE_EXIT
   
   mLock.UnlockUI
   If txtAnnounceNo.Visible And txtAnnounceNo.enabled Then
      txtAnnounceNo.SetFocus
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtDOC_NO_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtNoteErnAmt_Change()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Dim dblTotalPrice As Double: dblTotalPrice = val(UnFormat_Number(txtTotalPrice.Text))
   Dim dblNoteErnAmt As Double: dblNoteErnAmt = val(UnFormat_Number(txtNoteErnAmt.Text))
   Dim dblNoteErnPercent As Double
   
   If dblTotalPrice = 0 Then GoTo BEFORE_EXIT
   
   dblNoteErnPercent = (dblNoteErnAmt / dblTotalPrice) * 100
   If dblNoteErnPercent > 100 Then
      dblNoteErnPercent = 100
   End If
   
   If optPay(CONST_OPT_PAY_SOME).value Then
      txtNoteErnPercent.Text = Format$(dblNoteErnPercent, "##0.00")
      txtNoteRemainAmt.Text = Format$(dblTotalPrice * (dblNoteErnPercent / 100), "#,##0.00")
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtNoteErnAmt_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtNoteErnPercent_Change()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Call CalcNoteErnAmt
 
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtNoteErnPercent_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtP126_DocNo_Change()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If iMode = Add Or iMode = Edit Then GoTo BEFORE_EXIT
   If mP126_DocInfo.P126_ID = "" Then GoTo BEFORE_EXIT
   
   Call ClearScreen(True, False)
   Call ClearDetail
   Call ClearGrid
   
   iMode = Initial
   dMode = Initial
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call SetDetailMode(dMode)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtP126_DocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtP126_DocNo_KeyDown(KeyCode As Integer, Shift As Integer)
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If iMode = Add Or iMode = Edit Then GoTo BEFORE_EXIT
   If iMode = Initial Then
      mP126_DocInfo.P126_DOC_NO = Trim$(txtP126_DocNo.Text)
   End If
   
   If Not KeyCode = vbKeyReturn Then GoTo BEFORE_EXIT
   If Not CheckKeyPress_Permission(cmdSearch.tag, 13) Then GoTo BEFORE_EXIT
   If Not Validate_DocNo Then GoTo BEFORE_EXIT
   
   If Not LoadData() Then GoTo BEFORE_EXIT
   Call FillDetail

   iMode = Ready
   dMode = Initial
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)
   Call SetDetailMode(dMode)
   
   mLock.UnlockUI
   If txtP126_DocNo.Visible And txtP126_DocNo.enabled Then
      txtP126_DocNo.SetFocus
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtP126_DOC_NO_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtTotalPrice_Change()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Call CalcAvg_PriceSales
   
   If optPay(CONST_OPT_PAY_FULL).value Then
      txtNoteErnPercent.Text = ""
      txtNoteRemainAmt.Text = ""
      txtNoteErnAmt.Text = txtTotalPrice.Text
   ElseIf optPay(CONST_OPT_PAY_SOME).value Then
      Call CalcNoteErnAmt
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtTOTAL_PRICE_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

