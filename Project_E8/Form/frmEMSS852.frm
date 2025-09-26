VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmEMSS852 
   Appearance      =   0  'Flat
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7965
   ClientLeft      =   -1380
   ClientTop       =   315
   ClientWidth     =   15240
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7965
   ScaleWidth      =   15240
   ShowInTaskbar   =   0   'False
   Begin VB.Frame fraButtom 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "Frame4"
      Height          =   510
      Left            =   60
      TabIndex        =   85
      Top             =   6660
      Width           =   11805
      Begin VB.CommandButton cmdCancelCloseDoc 
         Caption         =   "ยกเลิกจบการประมูล"
         Height          =   375
         Left            =   8370
         TabIndex        =   173
         Top             =   45
         Width           =   1600
      End
      Begin VB.CommandButton cmdCloseDoc 
         Caption         =   "จบการประมูล"
         Height          =   375
         Left            =   8370
         TabIndex        =   169
         Top             =   45
         Width           =   1245
      End
      Begin VB.CommandButton cmdPrintMin 
         Caption         =   "พิมพ์บัญชีประเมินราคาขั้นต่ำ"
         Height          =   375
         Left            =   4890
         TabIndex        =   78
         Top             =   45
         Width           =   2145
      End
      Begin VB.CommandButton cmdPrint 
         Caption         =   "พิมพ์ใบแนบ"
         Height          =   375
         Left            =   7080
         TabIndex        =   79
         Top             =   45
         Width           =   1245
      End
      Begin VB.CommandButton cmdAdd 
         Caption         =   "เพิ่ม"
         Height          =   375
         Left            =   0
         TabIndex        =   74
         Top             =   45
         Width           =   1200
      End
      Begin VB.CommandButton cmdEdit 
         Caption         =   "แก้ไข"
         Height          =   375
         Left            =   1200
         TabIndex        =   75
         Top             =   45
         Width           =   1200
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "ลบ"
         Height          =   375
         Left            =   2430
         TabIndex        =   76
         Top             =   45
         Width           =   1200
      End
      Begin VB.CommandButton cmdSave 
         Caption         =   "บันทึก"
         Height          =   375
         Left            =   8850
         TabIndex        =   80
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   375
         Left            =   3660
         TabIndex        =   77
         Top             =   45
         Width           =   1200
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "ออก"
         Height          =   375
         Left            =   10230
         TabIndex        =   81
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ยกเลิก"
         Height          =   375
         Left            =   10230
         TabIndex        =   82
         Top             =   30
         Width           =   1335
      End
   End
   Begin VB.Frame fraMain 
      BackColor       =   &H00FFFFFF&
      Height          =   6750
      Left            =   30
      TabIndex        =   83
      Top             =   -90
      Width           =   11630
      Begin VB.Frame fra_User 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   405
         Left            =   90
         TabIndex        =   90
         Top             =   6300
         Width           =   11415
         Begin EMS.SmartTextBox txtCreate_DateTime 
            Height          =   315
            Left            =   3930
            TabIndex        =   91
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
            TabIndex        =   92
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
            TabIndex        =   93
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
            TabIndex        =   94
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
            TabIndex        =   98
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
            TabIndex        =   97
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
            TabIndex        =   96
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
            TabIndex        =   95
            Top             =   105
            Width           =   1140
         End
      End
      Begin VB.Frame fraUserDate 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   330
         Left            =   135
         TabIndex        =   84
         Top             =   6300
         Width           =   11310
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
         Height          =   1050
         Left            =   60
         TabIndex        =   86
         Top             =   180
         Width           =   11475
         Begin VB.Frame Frame1 
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   0  'None
            Height          =   315
            Left            =   9060
            TabIndex        =   170
            Top             =   570
            Width           =   2295
            Begin VB.OptionButton optAnnType 
               BackColor       =   &H00FFFFFF&
               Caption         =   "ขายรวม"
               Height          =   255
               Index           =   0
               Left            =   120
               TabIndex        =   172
               Top             =   30
               Width           =   975
            End
            Begin VB.OptionButton optAnnType 
               BackColor       =   &H00FFFFFF&
               Caption         =   "ขายแยก"
               Height          =   255
               Index           =   1
               Left            =   1230
               TabIndex        =   171
               Top             =   30
               Width           =   975
            End
         End
         Begin VB.CheckBox chkCancelAll 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ยกเลิกประกาศ"
            Height          =   315
            Left            =   1455
            TabIndex        =   7
            Top             =   570
            Width           =   1400
         End
         Begin VB.OptionButton optBidType 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ตกลงราคา"
            Height          =   255
            Index           =   1
            Left            =   3300
            TabIndex        =   2
            Top             =   165
            Width           =   1065
         End
         Begin VB.OptionButton optBidType 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประมูล"
            Height          =   255
            Index           =   0
            Left            =   2400
            TabIndex        =   1
            Top             =   165
            Width           =   800
         End
         Begin EMS.SmartTextBox txtYear 
            Height          =   315
            Left            =   1455
            TabIndex        =   0
            Top             =   135
            Width           =   675
            _ExtentX        =   1191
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
            Left            =   6900
            Picture         =   "frmEMSS852.frx":0000
            Style           =   1  'Graphical
            TabIndex        =   4
            TabStop         =   0   'False
            Top             =   135
            Width           =   365
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Index           =   0
            Left            =   11025
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   135
            Width           =   345
         End
         Begin EMS.SmartTextBox txtDoc_No 
            Height          =   315
            Left            =   8880
            TabIndex        =   5
            Top             =   135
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
            Left            =   5775
            TabIndex        =   3
            Top             =   135
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtCANCEL_ANN_REASONALL 
            Height          =   315
            Left            =   4200
            TabIndex        =   8
            TabStop         =   0   'False
            Top             =   570
            Width           =   4830
            _ExtentX        =   8520
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin VB.Label Label20 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "เหตุผลที่ยกเลิก "
            ForeColor       =   &H00000000&
            Height          =   225
            Left            =   3060
            TabIndex        =   121
            Top             =   615
            Width           =   1110
         End
         Begin VB.Label Label16 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ประจำปีงบประมาณ "
            ForeColor       =   &H00C00000&
            Height          =   195
            Left            =   90
            TabIndex        =   99
            Top             =   195
            Width           =   1350
         End
         Begin VB.Label lblDocNo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่ประกาศ "
            ForeColor       =   &H000000FF&
            Height          =   195
            Left            =   7840
            TabIndex        =   89
            Top             =   195
            Width           =   975
         End
         Begin VB.Label lblStampDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปิดประกาศ "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4620
            TabIndex        =   88
            Top             =   195
            Width           =   1140
         End
      End
      Begin EMS_Control.SmartTab stbDeal 
         Height          =   375
         Left            =   60
         TabIndex        =   10
         Top             =   1260
         Width           =   7545
         _ExtentX        =   13309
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
      Begin EMS_Control.SmartTab stbDetail 
         Height          =   375
         Left            =   60
         TabIndex        =   9
         Top             =   1260
         Width           =   7725
         _ExtentX        =   13626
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
      Begin VB.Frame frmGrid 
         BackColor       =   &H00F6CB8E&
         Height          =   4665
         Left            =   60
         TabIndex        =   87
         Top             =   1620
         Width           =   11535
         Begin VB.CheckBox chkDetailRemark 
            BackColor       =   &H00E8EFE0&
            Caption         =   "หมายเหตุรวม"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   80
            TabIndex        =   174
            Top             =   230
            Width           =   1320
         End
         Begin VB.CommandButton cmdDeleteDetail 
            Caption         =   "ลบรายการ"
            Height          =   315
            Left            =   10080
            TabIndex        =   26
            Top             =   3950
            Width           =   1365
         End
         Begin VB.CheckBox chkCancelDetail 
            BackColor       =   &H00F6CB8E&
            Caption         =   "ยกเลิก"
            Height          =   195
            Left            =   450
            TabIndex        =   22
            Top             =   4335
            Width           =   780
         End
         Begin GridEX20.GridEX grdEX 
            Height          =   2320
            Left            =   80
            TabIndex        =   11
            Top             =   560
            Width           =   11385
            _ExtentX        =   20082
            _ExtentY        =   4101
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
            FormatStyle(1)  =   "frmEMSS852.frx":0700
            FormatStyle(2)  =   "frmEMSS852.frx":085C
            FormatStyle(3)  =   "frmEMSS852.frx":090C
            FormatStyle(4)  =   "frmEMSS852.frx":09C0
            FormatStyle(5)  =   "frmEMSS852.frx":0A98
            FormatStyle(6)  =   "frmEMSS852.frx":0B50
            ImageCount      =   0
            PrinterProperties=   "frmEMSS852.frx":0C30
         End
         Begin EMS.SmartTextBox txtTime_Year 
            Height          =   315
            Left            =   600
            TabIndex        =   13
            Top             =   3260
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
            Left            =   2520
            TabIndex        =   14
            TabStop         =   0   'False
            Top             =   3260
            Width           =   1230
            _ExtentX        =   2170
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
         Begin EMS.SmartTextBox txtPrice_Min 
            Height          =   315
            Left            =   5205
            TabIndex        =   18
            Top             =   3600
            Width           =   1290
            _ExtentX        =   2275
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
         Begin EMS.SmartTextBox txtDoh_Name 
            Height          =   315
            Left            =   3795
            TabIndex        =   15
            Top             =   3260
            Width           =   3870
            _ExtentX        =   6826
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
         Begin EMS.SmartTextBox txtPrice_Sale 
            Height          =   315
            Left            =   8460
            TabIndex        =   16
            Top             =   3260
            Width           =   1560
            _ExtentX        =   2752
            _ExtentY        =   556
            Alignment       =   1
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   2
            MaxValue        =   9999999999
            MaxLength       =   16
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
            Left            =   2520
            TabIndex        =   20
            Top             =   3950
            Width           =   3980
            _ExtentX        =   7011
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
         Begin EMS.SmartTextBox txtLAST_EST_PRICE_MIN 
            Height          =   315
            Left            =   8640
            TabIndex        =   19
            TabStop         =   0   'False
            Top             =   3600
            Width           =   1380
            _ExtentX        =   2434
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
         Begin EMS.SmartTextBox txtCANCEL_ANN_REASON 
            Height          =   315
            Left            =   2520
            TabIndex        =   23
            Top             =   4290
            Width           =   7500
            _ExtentX        =   13229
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
            FixLength       =   -1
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
         Begin EMS.SmartTextBox txtEstimate_Value 
            Height          =   315
            Left            =   2520
            TabIndex        =   17
            Top             =   3600
            Width           =   1230
            _ExtentX        =   2170
            _ExtentY        =   556
            Alignment       =   1
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   2
            MaxValue        =   9999999999
            MaxLength       =   16
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Id              =   ""
            FixLength       =   -1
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
         Begin EMS.SmartTextBox txtTotPriceSale 
            Height          =   315
            Left            =   8460
            TabIndex        =   12
            Top             =   2910
            Width           =   1560
            _ExtentX        =   2752
            _ExtentY        =   556
            Alignment       =   1
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   2
            MaxValue        =   9999999999
            MaxLength       =   16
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
         Begin EMS.SmartTextBox txtPriceInsurance 
            Height          =   315
            Left            =   8640
            TabIndex        =   21
            Top             =   3950
            Width           =   1380
            _ExtentX        =   2434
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
         Begin VB.CommandButton cmdAddDetail 
            Caption         =   "เพิ่มรายการ"
            Height          =   315
            Left            =   10080
            TabIndex        =   24
            Top             =   3260
            Width           =   1365
         End
         Begin VB.CommandButton cmdEditDetail 
            Caption         =   "แก้ไขรายการ"
            Height          =   315
            Left            =   10080
            TabIndex        =   25
            Top             =   3600
            Width           =   1365
         End
         Begin EMS.SmartTextBox txtDetailRemark 
            Height          =   315
            Left            =   1440
            TabIndex        =   175
            Top             =   195
            Width           =   10020
            _ExtentX        =   17674
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   500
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
         Begin VB.Label Label15 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวนเงินหลักประกัน"
            ForeColor       =   &H00C00000&
            Height          =   195
            Left            =   7020
            TabIndex        =   168
            Top             =   4010
            Width           =   1560
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ราคาขาย (รวม)"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   7335
            TabIndex        =   166
            Top             =   2970
            Width           =   1035
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเหตุ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1800
            TabIndex        =   120
            Top             =   4010
            Width           =   675
         End
         Begin VB.Label Label24 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "เครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1560
            TabIndex        =   119
            Top             =   3320
            Width           =   915
         End
         Begin VB.Label Label25 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   $"frmEMSS852.frx":0E08
            ForeColor       =   &H00000000&
            Height          =   390
            Left            =   225
            TabIndex        =   118
            Top             =   3562
            Width           =   2250
         End
         Begin VB.Label Label26 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ราคาประเมินขั้นต่ำ "
            ForeColor       =   &H00C00000&
            Height          =   195
            Left            =   3840
            TabIndex        =   117
            Top             =   3660
            Width           =   1350
         End
         Begin VB.Label Label27 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ราคาขาย "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   7785
            TabIndex        =   116
            Top             =   3320
            Width           =   660
         End
         Begin VB.Label Label28 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ครั้งที่ "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   150
            TabIndex        =   115
            Top             =   3320
            Width           =   420
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ราคาประเมินขั้นต่ำครั้งหลังสุด"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6540
            TabIndex        =   114
            Top             =   3660
            Width           =   2040
         End
         Begin VB.Label Label17 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "เหตุผลที่ยกเลิก"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1410
            TabIndex        =   113
            Top             =   4320
            Width           =   1065
         End
      End
      Begin VB.Frame frmDoc 
         BackColor       =   &H00F6CB8E&
         Height          =   4695
         Left            =   60
         TabIndex        =   146
         Top             =   1620
         Visible         =   0   'False
         Width           =   11505
         Begin VB.CommandButton cmdPrintPayout 
            Caption         =   "พิมพ์ประกาศขายทอดตลาด"
            Height          =   345
            Left            =   9120
            TabIndex        =   53
            Top             =   4200
            Width           =   2250
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   1
            Left            =   4230
            Picture         =   "frmEMSS852.frx":0E3B
            Style           =   1  'Graphical
            TabIndex        =   45
            TabStop         =   0   'False
            Top             =   2265
            Width           =   375
         End
         Begin VB.Frame Frame3 
            BackColor       =   &H00F6CB8E&
            Height          =   3060
            Left            =   6795
            TabIndex        =   147
            Top             =   165
            Width           =   4650
            Begin EMS.SmartTextBox txtPostionDonName1 
               Height          =   315
               Left            =   1140
               TabIndex        =   49
               Top             =   960
               Width           =   2760
               _ExtentX        =   4868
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
            Begin EMS.SmartTextBox txtAnnRemark 
               Height          =   1260
               Left            =   1140
               TabIndex        =   51
               Top             =   1380
               Width           =   3450
               _ExtentX        =   6085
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
            Begin EMS.ComboSelect cboDocName1 
               Height          =   315
               Left            =   1140
               TabIndex        =   48
               Top             =   540
               Width           =   2760
               _ExtentX        =   4868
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
            Begin VB.Label Label35 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ชื่อ"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   885
               TabIndex        =   150
               Top             =   615
               Width           =   195
            End
            Begin VB.Label Label37 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ตำแหน่ง"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   480
               TabIndex        =   149
               Top             =   975
               Width           =   600
            End
            Begin VB.Label Label36 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "หมายเหตุ"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   405
               TabIndex        =   148
               Top             =   1395
               Width           =   675
            End
         End
         Begin MSMask.MaskEdBox mskAuctionTime 
            Height          =   330
            Left            =   2940
            TabIndex        =   47
            Top             =   3045
            Width           =   570
            _ExtentX        =   1005
            _ExtentY        =   582
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   5
            Mask            =   "##:##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtAnnSubject 
            Height          =   315
            Left            =   1845
            TabIndex        =   39
            Top             =   300
            Width           =   4845
            _ExtentX        =   8546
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
         Begin EMS.SmartTextBox txtAnnWish 
            Height          =   315
            Left            =   2940
            TabIndex        =   40
            Top             =   705
            Width           =   3720
            _ExtentX        =   6562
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
         Begin EMS.SmartTextBox txtAnnErnAmt 
            Height          =   315
            Left            =   2940
            TabIndex        =   41
            Top             =   1080
            Width           =   1440
            _ExtentX        =   2540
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
         Begin EMS.SmartTextBox txtAnnShowPlace 
            Height          =   315
            Left            =   2940
            TabIndex        =   42
            Top             =   1485
            Width           =   3720
            _ExtentX        =   6562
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
         Begin EMS.SmartTextBox txtAnnShowPlaceby 
            Height          =   315
            Left            =   2940
            TabIndex        =   43
            Top             =   1875
            Width           =   3720
            _ExtentX        =   6562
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
         Begin MSMask.MaskEdBox MskDate 
            Height          =   315
            Index           =   1
            Left            =   2940
            TabIndex        =   44
            Top             =   2265
            Width           =   1275
            _ExtentX        =   2249
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtAnnAuctionPlace 
            Height          =   315
            Left            =   2940
            TabIndex        =   46
            Top             =   2655
            Width           =   3720
            _ExtentX        =   6562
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
         Begin VB.Label Label41 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "เรื่อง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1350
            TabIndex        =   159
            Top             =   345
            Width           =   405
         End
         Begin VB.Label Label22 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "มีความประสงค์จะขายทอดตลาด"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   690
            TabIndex        =   158
            Top             =   750
            Width           =   2205
         End
         Begin VB.Label Label23 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "เงินสดหรือแคชเชียร์เช็คเป็นเงิน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   600
            TabIndex        =   157
            Top             =   1140
            Width           =   2295
         End
         Begin VB.Label Label29 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ให้ติดต่อขอดูสภาพสิ่งของที่จะขายได้ ณ ที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   105
            TabIndex        =   156
            Top             =   1530
            Width           =   2790
         End
         Begin VB.Label Label30 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ในวันและเวลาราชการ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1275
            TabIndex        =   155
            Top             =   1920
            Width           =   1620
         End
         Begin VB.Label Label31 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ประมูลในวันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1860
            TabIndex        =   154
            Top             =   2310
            Width           =   1035
         End
         Begin VB.Label Label32 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ณ ที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   2490
            TabIndex        =   153
            Top             =   2700
            Width           =   360
         End
         Begin VB.Label Label33 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ตั้งแต่เวลา"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   2085
            TabIndex        =   152
            Top             =   3090
            Width           =   765
         End
         Begin VB.Label Label34 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "น. เป็นต้นไป"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3495
            TabIndex        =   151
            Top             =   3090
            Width           =   990
         End
      End
      Begin VB.Frame frmGov 
         BackColor       =   &H00F6CB8E&
         Height          =   4695
         Left            =   60
         TabIndex        =   122
         Top             =   1620
         Visible         =   0   'False
         Width           =   11505
         Begin EMS.SmartTextBox txtComEstimateAmt 
            Height          =   315
            Left            =   9240
            TabIndex        =   62
            Top             =   1650
            Width           =   1515
            _ExtentX        =   2672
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
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   320
            Index           =   1
            Left            =   3780
            TabIndex        =   160
            TabStop         =   0   'False
            Top             =   210
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   4
            Left            =   10800
            Picture         =   "frmEMSS852.frx":153B
            Style           =   1  'Graphical
            TabIndex        =   59
            TabStop         =   0   'False
            Top             =   1290
            Width           =   375
         End
         Begin VB.CommandButton cmdSaveDetail 
            Caption         =   "พิมพ์บันทึกข้อตกลง"
            Height          =   345
            Left            =   9810
            TabIndex        =   73
            Top             =   4230
            Width           =   1560
         End
         Begin EMS.SmartTextBox txtSubGov 
            Height          =   315
            Left            =   1620
            TabIndex        =   50
            Top             =   210
            Width           =   1395
            _ExtentX        =   2461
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
         Begin EMS.SmartTextBox txtFollowApporve 
            Height          =   315
            Left            =   1620
            TabIndex        =   57
            Top             =   1290
            Width           =   7170
            _ExtentX        =   12647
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
         Begin EMS.SmartTextBox txtAppAmountDetail 
            Height          =   315
            Left            =   5490
            TabIndex        =   61
            Top             =   1650
            Width           =   735
            _ExtentX        =   1296
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   0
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
         Begin EMS.SmartTextBox txtTel 
            Height          =   315
            Left            =   8655
            TabIndex        =   54
            TabStop         =   0   'False
            Top             =   210
            Width           =   1395
            _ExtentX        =   2461
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtSubject 
            Height          =   315
            Left            =   1620
            TabIndex        =   55
            Top             =   570
            Width           =   9525
            _ExtentX        =   16801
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
         Begin EMS.SmartTextBox txtInform 
            Height          =   315
            Left            =   1620
            TabIndex        =   56
            Top             =   930
            Width           =   9525
            _ExtentX        =   16801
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
         Begin EMS.SmartTextBox txtSignPos 
            Height          =   315
            Left            =   6645
            TabIndex        =   72
            Top             =   3780
            Width           =   2220
            _ExtentX        =   3916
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
         Begin MSMask.MaskEdBox MskDate 
            Height          =   315
            Index           =   4
            Left            =   9480
            TabIndex        =   58
            Top             =   1290
            Width           =   1275
            _ExtentX        =   2249
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtApprove 
            Height          =   315
            Left            =   1635
            TabIndex        =   60
            Top             =   1650
            Width           =   3180
            _ExtentX        =   5609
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
         Begin EMS.ComboSelect cboSignName 
            Height          =   315
            Left            =   6645
            TabIndex        =   71
            Top             =   3390
            Width           =   2220
            _ExtentX        =   3916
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
         Begin VB.Frame Frame6 
            BackColor       =   &H00F6CB8E&
            Caption         =   "ผู้ซื้อ"
            Height          =   1335
            Left            =   60
            TabIndex        =   123
            Top             =   1950
            Width           =   11415
            Begin VB.ComboBox cboConPrv 
               Height          =   315
               Left            =   9315
               TabIndex        =   69
               Top             =   540
               Width           =   1905
            End
            Begin EMS.SmartTextBox txtResualt 
               Height          =   315
               Left            =   1575
               TabIndex        =   63
               Top             =   180
               Width           =   2940
               _ExtentX        =   5186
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
            Begin EMS.SmartTextBox txtAddNo 
               Height          =   315
               Left            =   5595
               TabIndex        =   64
               Top             =   180
               Width           =   1800
               _ExtentX        =   3175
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
            Begin EMS.SmartTextBox txtMoo 
               Height          =   315
               Left            =   7980
               TabIndex        =   65
               Top             =   180
               Width           =   660
               _ExtentX        =   1164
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
            Begin EMS.SmartTextBox txtRoad 
               Height          =   315
               Left            =   9315
               TabIndex        =   66
               Top             =   180
               Width           =   1890
               _ExtentX        =   3334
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
            Begin EMS.SmartTextBox txtTumbon 
               Height          =   315
               Left            =   1575
               TabIndex        =   67
               Top             =   540
               Width           =   2940
               _ExtentX        =   5186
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
            Begin EMS.SmartTextBox txtDistinct 
               Height          =   315
               Left            =   5595
               TabIndex        =   68
               Top             =   540
               Width           =   1800
               _ExtentX        =   3175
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
            Begin EMS.SmartTextBox txtSendPrice 
               Height          =   315
               Left            =   1575
               TabIndex        =   70
               Top             =   900
               Width           =   1695
               _ExtentX        =   2990
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               InputStyle      =   2
               MaxValue        =   99999999999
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
            Begin VB.Label Label65 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "เป็นผู้เสนอราคา"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   0
               TabIndex        =   132
               Top             =   930
               Width           =   1485
            End
            Begin VB.Label Label64 
               BackStyle       =   0  'Transparent
               Caption         =   "บาท"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   3390
               TabIndex        =   131
               Top             =   930
               Width           =   555
            End
            Begin VB.Label Label52 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "บ้านเลขที่"
               ForeColor       =   &H00000000&
               Height          =   285
               Left            =   4830
               TabIndex        =   130
               Top             =   270
               Width           =   705
            End
            Begin VB.Label Label51 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "หมู่"
               ForeColor       =   &H00000000&
               Height          =   285
               Left            =   7665
               TabIndex        =   129
               Top             =   210
               Width           =   285
            End
            Begin VB.Label Label50 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "ถนน"
               ForeColor       =   &H00000000&
               Height          =   285
               Left            =   8790
               TabIndex        =   128
               Top             =   240
               Width           =   495
            End
            Begin VB.Label Label49 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "แขวง/ตำบล"
               ForeColor       =   &H00000000&
               Height          =   285
               Left            =   210
               TabIndex        =   127
               Top             =   540
               Width           =   1275
            End
            Begin VB.Label Label48 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "อำเภอ/เขต"
               ForeColor       =   &H00000000&
               Height          =   285
               Left            =   4620
               TabIndex        =   126
               Top             =   540
               Width           =   915
            End
            Begin VB.Label Label47 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "จังหวัด"
               ForeColor       =   &H00000000&
               Height          =   285
               Left            =   8790
               TabIndex        =   125
               Top             =   570
               Width           =   495
            End
            Begin VB.Label Label63 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "ปรากฏว่า"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   570
               TabIndex        =   124
               Top             =   225
               Width           =   915
            End
         End
         Begin EMS.SmartTextBox txtDescAdderss 
            Height          =   315
            Left            =   4185
            TabIndex        =   161
            TabStop         =   0   'False
            Top             =   210
            Width           =   3960
            _ExtentX        =   6985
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
         Begin MSMask.MaskEdBox MskAddress 
            Height          =   315
            Left            =   3060
            TabIndex        =   52
            Top             =   210
            Width           =   690
            _ExtentX        =   1217
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin VB.Label Label62 
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   10830
            TabIndex        =   145
            Top             =   1680
            Width           =   345
         End
         Begin VB.Label Label61 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "คณะกรรมการฯ ประเมินเป็นเงิน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6840
            TabIndex        =   144
            Top             =   1710
            Width           =   2325
         End
         Begin VB.Label Label44 
            BackStyle       =   0  'Transparent
            Caption         =   "รายการ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6240
            TabIndex        =   143
            Top             =   1710
            Width           =   555
         End
         Begin VB.Label Label43 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "อนุมัติดำเนินการ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   270
            TabIndex        =   142
            Top             =   1710
            Width           =   1305
         End
         Begin VB.Label Label42 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ลงวันที่"
            ForeColor       =   &H00000000&
            Height          =   210
            Left            =   8940
            TabIndex        =   141
            Top             =   1350
            Width           =   480
         End
         Begin VB.Label Label45 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5955
            TabIndex        =   140
            Top             =   3825
            Width           =   630
         End
         Begin VB.Label Label46 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6225
            TabIndex        =   139
            Top             =   3435
            Width           =   360
         End
         Begin VB.Label Label21 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "เรียน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1170
            TabIndex        =   138
            Top             =   975
            Width           =   375
         End
         Begin VB.Label Label59 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "เรื่อง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1170
            TabIndex        =   137
            Top             =   615
            Width           =   375
         End
         Begin VB.Label Label55 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "โทร"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   8190
            TabIndex        =   136
            Top             =   255
            Width           =   375
         End
         Begin VB.Label Label56 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ส่วนราชการ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   450
            TabIndex        =   135
            Top             =   255
            Width           =   1095
         End
         Begin VB.Label Label54 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ตามอนุมัติ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   300
            TabIndex        =   134
            Top             =   1350
            Width           =   1275
         End
         Begin VB.Label Label53 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "จำนวน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4890
            TabIndex        =   133
            Top             =   1710
            Width           =   555
         End
      End
      Begin VB.Frame frmComitte 
         BackColor       =   &H00F6CB8E&
         Height          =   4695
         Left            =   60
         TabIndex        =   101
         Top             =   1620
         Width           =   11505
         Begin VB.Frame Frame2 
            BackColor       =   &H00F6CB8E&
            Caption         =   "กรรมการขายทอดตลาด"
            Height          =   1620
            Left            =   90
            TabIndex        =   110
            Top             =   2220
            Width           =   11340
            Begin EMS.ComboSelect cboCommittee_Sale1 
               Height          =   315
               Left            =   3300
               TabIndex        =   33
               Top             =   270
               Width           =   2535
               _ExtentX        =   4471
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
            Begin EMS.ComboSelect cboCommittee_Sale2 
               Height          =   315
               Left            =   3285
               TabIndex        =   35
               Top             =   690
               Width           =   2535
               _ExtentX        =   4471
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
            Begin EMS.ComboSelect cboCommittee_Sale3 
               Height          =   315
               Left            =   3285
               TabIndex        =   37
               Top             =   1110
               Width           =   2535
               _ExtentX        =   4471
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
            Begin EMS.SmartTextBox txtPositionSale1 
               Height          =   315
               Left            =   8610
               TabIndex        =   34
               Top             =   270
               Width           =   2535
               _ExtentX        =   4471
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
            Begin EMS.SmartTextBox txtPositionSale2 
               Height          =   315
               Left            =   8610
               TabIndex        =   36
               Top             =   690
               Width           =   2535
               _ExtentX        =   4471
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
            Begin EMS.SmartTextBox txtPositionSale3 
               Height          =   315
               Left            =   8610
               TabIndex        =   38
               Top             =   1110
               Width           =   2535
               _ExtentX        =   4471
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
            Begin VB.Label lblCommitteeSalePos2 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ตำแหน่งกรรมการขายทอดตลาด "
               ForeColor       =   &H00C00000&
               Height          =   195
               Left            =   6300
               TabIndex        =   165
               Top             =   1140
               Width           =   2250
            End
            Begin VB.Label lblCommitteeSalePos1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ตำแหน่งกรรมการขายทอดตลาด "
               ForeColor       =   &H00C00000&
               Height          =   195
               Left            =   6300
               TabIndex        =   164
               Top             =   750
               Width           =   2250
            End
            Begin VB.Label lblPesidentSalePos2 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ขายทอดตลาด"
               ForeColor       =   &H00C00000&
               Height          =   195
               Left            =   6420
               TabIndex        =   163
               Top             =   420
               Width           =   945
            End
            Begin VB.Label lblPesidentSalePos1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ตำแหน่งประธานคณะกรรมการ"
               ForeColor       =   &H00C00000&
               Height          =   195
               Left            =   6420
               TabIndex        =   162
               Top             =   240
               Width           =   2130
            End
            Begin VB.Label Label19 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ประธานคณะกรรมการขายทอดตลาด "
               ForeColor       =   &H00C00000&
               Height          =   195
               Left            =   750
               TabIndex        =   100
               Top             =   315
               Width           =   2520
            End
            Begin VB.Label Label14 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "กรรมการขายทอดตลาด "
               ForeColor       =   &H00C00000&
               Height          =   195
               Left            =   1620
               TabIndex        =   112
               Top             =   735
               Width           =   1650
            End
            Begin VB.Label Label12 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "กรรมการขายทอดตลาด "
               ForeColor       =   &H00C00000&
               Height          =   195
               Left            =   1620
               TabIndex        =   111
               Top             =   1155
               Width           =   1650
            End
         End
         Begin VB.Frame Frame5 
            BackColor       =   &H00F6CB8E&
            Caption         =   "กรรมการประเมินราคาขั้นต่ำ"
            Height          =   1695
            Left            =   90
            TabIndex        =   102
            Top             =   330
            Width           =   11340
            Begin EMS.ComboSelect cboCommittee_min1 
               Height          =   315
               Left            =   3285
               TabIndex        =   27
               Top             =   270
               Width           =   2535
               _ExtentX        =   4471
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
            Begin EMS.SmartTextBox txtPosition_1 
               Height          =   315
               Left            =   8610
               TabIndex        =   28
               Top             =   270
               Width           =   2535
               _ExtentX        =   4471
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
            Begin EMS.ComboSelect cboCommittee_min2 
               Height          =   315
               Left            =   3285
               TabIndex        =   29
               Top             =   690
               Width           =   2535
               _ExtentX        =   4471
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
            Begin EMS.SmartTextBox txtPosition_2 
               Height          =   315
               Left            =   8610
               TabIndex        =   30
               Top             =   690
               Width           =   2535
               _ExtentX        =   4471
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
            Begin EMS.ComboSelect cboCommittee_min3 
               Height          =   315
               Left            =   3285
               TabIndex        =   31
               Top             =   1110
               Width           =   2535
               _ExtentX        =   4471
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
            Begin EMS.SmartTextBox txtPosition_3 
               Height          =   315
               Left            =   8610
               TabIndex        =   32
               Top             =   1110
               Width           =   2535
               _ExtentX        =   4471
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
            Begin VB.Label Label6 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ตำแหน่งกรรมการประเมินราคาขั้นต่ำ"
               ForeColor       =   &H00C00000&
               Height          =   195
               Left            =   5940
               TabIndex        =   109
               Top             =   1140
               Width           =   2565
            End
            Begin VB.Label Label5 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ตำแหน่งกรรมการประเมินราคาขั้นต่ำ"
               ForeColor       =   &H00C00000&
               Height          =   195
               Left            =   5940
               TabIndex        =   108
               Top             =   720
               Width           =   2565
            End
            Begin VB.Label Label4 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ประเมินราคาขั้นต่ำ "
               ForeColor       =   &H00C00000&
               Height          =   195
               Left            =   6390
               TabIndex        =   107
               Top             =   420
               Width           =   1350
            End
            Begin VB.Label Label3 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ตำแหน่งประธานคณะกรรมการ"
               ForeColor       =   &H00C00000&
               Height          =   195
               Left            =   6375
               TabIndex        =   106
               Top             =   240
               Width           =   2130
            End
            Begin VB.Label Label18 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "กรรมการประเมินราคาขั้นต่ำ "
               ForeColor       =   &H00C00000&
               Height          =   195
               Left            =   1245
               TabIndex        =   105
               Top             =   1155
               Width           =   2010
            End
            Begin VB.Label Label13 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "กรรมการประเมินราคาขั้นต่ำ "
               ForeColor       =   &H00C00000&
               Height          =   195
               Left            =   1245
               TabIndex        =   104
               Top             =   735
               Width           =   2010
            End
            Begin VB.Label Label60 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ประธานคณะกรรมการประเมินราคาขั้นต่ำ "
               ForeColor       =   &H00C00000&
               Height          =   195
               Left            =   375
               TabIndex        =   103
               Top             =   315
               Width           =   2880
            End
         End
      End
      Begin VB.Label lblDocStatus 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "สถานะ -"
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   7770
         TabIndex        =   167
         Top             =   1260
         Width           =   555
      End
   End
End
Attribute VB_Name = "frmEMSS852"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS852"
Private Const SCREEN_ID = "EMSS852"
Private Const TITLE_NAME = "ประกาศขายทอดตลาด"
Private Const MAIN_WIDTH = 11550
Private Const MAIN_HEIGHT = 6630
Private Const MAIN_TOP = -45
Private Const MAIN_LEFT = 90

Private Const CONST_DOC_STATUS_O = "O"
Private Const CONST_DOC_STATUS_DIS_O = "สร้างทำประกาศ"
Private Const CONST_DOC_STATUS_W = "W"
Private Const CONST_DOC_STATUS_DIS_W = "ยกเลิกประกาศ"
Private Const CONST_DOC_STATUS_C = "C"
Private Const CONST_DOC_STATUS_DIS_C = "จบการประมูล (ชำระครบแล้ว)"
Private Const CONST_DOC_STATUS_P = "P"
Private Const CONST_DOC_STATUS_DIS_P = "จบการประมูล (ชำระบางส่วน)"
Private Const CONST_DOC_STATUS_X = "X"
Private Const CONST_DOC_STATUS_DIS_X = "จบการประมูล"
'############# command #####################
Private Const FBUTTOM_WIDTH = 11445
Private Const FBUTTOM_HEIGHT = 510
Private Const FBUTTOM_TOP = 6660
Private Const FBUTTOM_LEFT = 90
'############### Shape Back Ground #########
Private Const SHAPE_WIDTH = 11415
Private Const SHAPE_HEIGHT = 3360
Private Const SHAPE_TOP = 2820
Private Const SHAPE_LEFT = 60
'############## TAB CONTROL ################
Private Const TAB_WIDTH = 2580
Private Const TAB_HEIGHT = 375
Private Const TAB_TOP = 2325
Private Const TAB_LEFT = 135
'############# fra_1 frmGrid #####################
Private Const FRA_CONTROL_WIDTH = 11295
Private Const FRA_CONTROL_HEIGHT = 3285
Private Const FRA_CONTROL_TOP = 2850
Private Const FRA_CONTROL_LEFT = 120
Private Const CONST_Y = "Y"
Private Const CONST_N = "N"
Private Const CONST_O = "O"
Private Const CONST_W = "W"
Private Const CONST_C = "C"
Private Const CONST_Y_DETAIL = "ยกเลิกขายทอดตลาด"
Private Const CONST_Y_BAIL_DETAIL = "ยกเลิกขายทอดตลาด (รับเงินหลักประกันแล้ว)"
Private Const CONST_N_DETAIL = "ขายทอดตลาด"
Private Const CONST_BAIL_DETAIL = "รับเงินหลักประกันแล้ว"
Private Const CONST_COL_COUNT = 22
Private Const CONST_NO = 0
Private Const CONST_TIMES_YEAR = 1 '  ครั้งที่ / ปี
Private Const CONST_DOH_NO = 2 '   หมายเลขเครื่องจักรกล
Private Const CONST_DOH_NAME = 3 ' รายละเอียดเครื่องจักรกล
Private Const CONST_ESTIMATE_VALUE = 4 ' ราคาประเมินตามสภาพที่เป็นจริง
Private Const CONST_PRESENT_VALUE = 5  ' ราคาประเมินตามสภาพที่เป็นจริง ที่ได้รับอนุมัติ
Private Const CONST_PRICE_MIN = 6 '   ประเมินราคาขั้นต่ำ
Private Const CONST_PRICE_INSURANCE = 7 ' จำนวนเงินหลักประกัน
Private Const CONST_PRICE_SALES = 8 ' ราคาขาย
Private Const CONST_STATUS = 9 ' สถานะ
Private Const CONST_REMARK = 10 ' หมายเหตุ
Private Const CONST_DISPOSAL_D_ID = 11 ' Id ของ DISPOSAL_D
Private Const CONST_DISPOSAL_ID = 12 ' Id ของ DISPOSAL
Private Const CONST_APPROVE_ID = 13 '  Id ของ APPROVE_ID
Private Const CONST_DOH_ID = 14 '   ID เครื่องจักรกล
Private Const CONST_JN2_ID = 15 '   ID ของ จน.2
Private Const CONST_CANCEL_ANN_REASON = 16 '   สาเหตุที่ยกเลิกประกาศขายทอดตลาด
Private Const CONST_CANCEL_ANN_FLAG = 17 ' สถานะยกเลิกประกาศขายทอดตลาดรายคัน Y:  ยกเลิกประกาศ N:  ใช้งาน
Private Const CONST_DISPOSAL_METHOD_ID = 18
Private Const CONST_LAST_EST_PRICE_MIN = 19
Private Const CONST_CAN_CANCEL = 20
Private Const CONST_REC_BAIL = 21

Private Type TypeMode
   Mode As Enum_ScrMode
End Type


Private mConPrv() As String
Private mConPrvID As String
Private mConPrvName As String

Private mScreenMasterMode As TypeMode
Private mScreenDetailMode As TypeMode
Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private mEDocNo As String
Private mOBJECT_CODE As String
Private out_ANN_SUBJECT As String
Private out_ANN_WISH As String
Private out_ANN_ERN_AMT As String
Private out_ANN_SHOW_PLACE As String
Private out_ANN_SHOW_PLACE_BY As String
Private out_ANN_AUCTION_PLACE As String
Private out_ANN_AUCTION_DATETIME As String
Private out_ANN_SIGN_NAME As String
Private out_ANN_SIGN_POS As String
Private out_ANN_REMARK As String
Private out_DETAIL_REMARK As String
Private out_NOTE_ORG_PART As String
Private out_NOTE_SUBJECT As String
Private out_NOTE_INFORM As String
Private out_NOTE_APPR_DESC As String
Private out_NOTE_APPR_DATE As String
Private out_NOTE_APPR_PROC_DESC As String
Private out_NOTE_APPR_PROC_AMT As String
Private out_NOTE_COST_AMT As String
Private out_NOTE_BIDDER_NAME As String
Private out_NOTE_BIDDER_NO As String
Private out_NOTE_BIDDER_MOO As String
Private out_NOTE_BIDDER_ROAD As String
Private out_NOTE_BIDDER_TUMBON As String
Private out_NOTE_BIDDER_AMPHUR As String
Private out_NOTE_BIDDER_PROVINCE As String
Private out_NOTE_BIDDER_PRICE As String
Private out_NOTE_SIGN_NAME As String
Private out_NOTE_SIGN_POS As String
Private mCanEDIT As String
Private mCanCANCEL As String
Private s_DOC_STATUS As String
Private s_SUB_STATUS As String
Private sJN1DocDate As String
Private mRcpBailCnt As Integer

Public Property Let gOBJECT_CODE(pData As String)
      mOBJECT_CODE = pData
End Property

Private Sub cboCommittee_min1_Change()
   txtPosition_1.Text = cboCommittee_min1.Text2
End Sub

Private Sub cboCommittee_min1_Click()
   txtPosition_1.Text = cboCommittee_min1.Text2
End Sub

Private Sub cboCommittee_min2_Change()
   txtPosition_2.Text = cboCommittee_min2.Text2
End Sub

Private Sub cboCommittee_min2_Click()
   txtPosition_2.Text = cboCommittee_min2.Text2
End Sub

Private Sub cboCommittee_min3_Change()
   txtPosition_3.Text = cboCommittee_min3.Text2
End Sub

Private Sub cboCommittee_min3_Click()
   txtPosition_3.Text = cboCommittee_min3.Text2
End Sub

' ADDed 01/06/2554

Private Sub cboCommittee_Sale1_Change()
   txtPositionSale1.Text = cboCommittee_Sale1.Text2
End Sub
Private Sub cboCommittee_Sale1_Click()
   txtPositionSale1.Text = cboCommittee_Sale1.Text2
End Sub
Private Sub cboCommittee_Sale2_Change()
   txtPositionSale2.Text = cboCommittee_Sale2.Text2
End Sub
Private Sub cboCommittee_Sale2_Click()
   txtPositionSale2.Text = cboCommittee_Sale2.Text2
End Sub
Private Sub cboCommittee_Sale3_Change()
   txtPositionSale3.Text = cboCommittee_Sale3.Text2
End Sub
Private Sub cboCommittee_Sale3_Click()
   txtPositionSale3.Text = cboCommittee_Sale3.Text2
End Sub

' END Added

Private Sub cboDocName1_Change()
   txtPostionDonName1.Text = cboDocName1.Text2
End Sub
Private Sub cboDocName1_Click()
   txtPostionDonName1.Text = cboDocName1.Text2
End Sub
Private Sub cboSignName_Change()
   txtSignPos.Text = cboSignName.Text2
End Sub
Private Sub cboSignName_Click()
   txtSignPos.Text = cboSignName.Text2
End Sub
Private Sub chkCancelAll_Click()
   If chkCancelAll.value = 1 Then
      txtCANCEL_ANN_REASONALL.enabled = True
   Else
      txtCANCEL_ANN_REASONALL.enabled = False
      txtCANCEL_ANN_REASONALL.Text = ""
   End If
End Sub
Private Sub chkCancelDetail_Click()
   If Me.chkCancelDetail.value = 1 Then
      Me.txtCANCEL_ANN_REASON.Locked = Not (True And chkCancelDetail.enabled)
   Else
       Me.txtCANCEL_ANN_REASON.Locked = True
       txtCANCEL_ANN_REASON.Text = ""
   End If
End Sub

Private Sub chkDetailRemark_Click()
On Error GoTo ErrHandle
   
   Dim i As Integer
   Dim iRow As Integer
   
   If chkDetailRemark.value = 0 Then
      txtDetailRemark.Text = ""
   Else
      iRow = grdEX.Row
      For i = 1 To mCArray.ItemCount
         mCArray(i, CONST_REMARK) = ""
      Next i
      mCGridEx.Rebind
      grdEX.Row = iRow
   End If
   
   Call FillData
   Call ControlEditDetail
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkDetailRemark_Click")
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
   optBidType.Item(0).value = True
   optAnnType(0).value = True
   mCanCANCEL = "True"
   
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
   Call ClearData_Detail
   'Call Case_AddData
   'Call Lock_ForEdit(True, False)
   'mLock.UnlockUI
   'If cmdFind(1).enabled Then cmdFind(1).SetFocus
   If Not Validate_Year(txtYear, True) Then
      mLock.UnlockUI
      txtYear.SetFocus
      GoTo BEFORE_EXIT
   End If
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

'Private Sub CheckNotEditData(ByVal blnEditData As Boolean)
'On Error GoTo ErrHandle

'If Trim$(txtYear.Tag) <> EQ_DISPOSAL_STATUS_OPEN Then
'   Call GetResMsg(0, "เอกสารนี้ไม่อยู่ในสถานะแก้ไขข้อมูลได้", , vbInformation, MSG_TITLE_INFORMATION)
'   cmdAdd.Enabled = cBoolTag(cmdAdd.Tag)   'True
'   cmdEdit.Enabled = False
'   cmdDelete.Enabled = False
'   cmdExit.Enabled = True
'   cmdPrint.Enabled = cBoolTag(cmdPrint.Tag)   'True
'   cmdPrintMin.Enabled = cBoolTag(cmdPrintMin.Tag)   'True
'End If
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "CheckNotEditData")
'   Err.Raise gErrhandler.LastErrNo, "CheckNotEditData", gErrhandler.LastErrMsg
'End Sub

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim blnNotEditData As Boolean
   Dim blnEdit As Boolean
   Dim ErrCode As Long
   If mScreenMasterMode.Mode = Edit Then blnEdit = True Else blnEdit = False
   mScreenMasterMode.Mode = Initial
   Call bSetUI(mScreenMasterMode.Mode)
   cmdEditDetail.Caption = "แก้ไขรายการ"
   cmdDeleteDetail.Caption = "ลบรายการ"
   Call mCArray.Clear
   Call mCGridEx.Rebind
   If blnEdit Then
      txtDoc_No.Text = mEDocNo
      If Not LoadData(ErrCode, "E", mEDocNo, blnNotEditData) Then GoTo BEFORE_EXIT
      Call Chk_Enable_Master(ErrCode)
      If ErrCode <> RET_DATA_NOT_FOUND Then
         Call Check_DocStatus(Trim$(txtYear.tag))
      End If
      Call FillData
   Else
      txtDoc_No.Text = ""
   End If
   mLock.UnlockUI
   If txtDoc_No.enabled Then txtDoc_No.SetFocus
   stbDetail.Selected(0) = True
   stbDeal.Selected(0) = True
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

Private Sub Chk_Enable_Master(ByVal ErrCode As Long)
On Error GoTo ErrHandle
   If ErrCode = RET_DATA_NOT_FOUND Then
      cmdAdd.Visible = True: cmdAdd.enabled = cBoolTag(cmdAdd.tag)   'True
      cmdSaveDetail.enabled = False
      cmdPrintPayout.enabled = False
      cmdEdit.Visible = False: cmdEdit.enabled = False
      cmdDelete.Visible = False: cmdDelete.enabled = False
      cmdSearch.Visible = True: cmdSearch.enabled = cBoolTag(cmdSearch.tag)    'True
      cmdSave.Visible = False: cmdSave.enabled = False
      cmdCancel.Visible = False: cmdCancel.enabled = False
      cmdExit.Visible = True: cmdExit.enabled = True
      cmdPrint.Visible = False: cmdPrint.enabled = False
      cmdPrintMin.Visible = False: cmdPrintMin.enabled = False
   Else
      cmdSaveDetail.enabled = cBoolTag(cmdSaveDetail.tag)
      cmdPrintPayout.enabled = cBoolTag(cmdPrintPayout.tag)
      cmdAdd.Visible = True: cmdAdd.enabled = cBoolTag(cmdAdd.tag)  'True
      cmdEdit.Visible = True: cmdEdit.enabled = cBoolTag(cmdEdit.tag)    'True
      cmdDelete.Visible = True: cmdDelete.enabled = cBoolTag(cmdDelete.tag)    ' True
      cmdSearch.Visible = True: cmdSearch.enabled = cBoolTag(cmdSearch.tag)    'True
      cmdCloseDoc.enabled = cBoolTag(cmdCloseDoc.tag)
      cmdCancelCloseDoc.enabled = cBoolTag(cmdCancelCloseDoc.tag)
      cmdSave.Visible = False: cmdSave.enabled = False
      cmdCancel.Visible = False: cmdCancel.enabled = False
      cmdExit.Visible = True: cmdExit.enabled = True
      cmdPrint.Visible = True: cmdPrint.enabled = cBoolTag(cmdPrint.tag)     'True
      cmdPrintMin.Visible = True: cmdPrintMin.enabled = cBoolTag(cmdPrintMin.tag)     'True

      If s_DOC_STATUS <> "" Then
         If CONST_DOC_STATUS_O <> s_DOC_STATUS And CONST_DOC_STATUS_W <> s_DOC_STATUS Then
            cmdEdit.enabled = False
            cmdDelete.enabled = False
         End If
         
         Select Case s_DOC_STATUS
            Case CONST_DOC_STATUS_O
               cmdCloseDoc.Visible = True
               cmdCancelCloseDoc.Visible = False
               
            Case CONST_DOC_STATUS_W
               cmdCloseDoc.Visible = False
               cmdCancelCloseDoc.Visible = False
               
            Case CONST_DOC_STATUS_C
               Select Case s_SUB_STATUS
                  Case "P", "X"
                     cmdCloseDoc.Visible = False
                     cmdCancelCloseDoc.Visible = True
                  Case Else
                     cmdCloseDoc.Visible = False
                     cmdCancelCloseDoc.Visible = False
               End Select
         End Select
         
      End If
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Chk_Enable_Master")
   Err.Raise gErrhandler.LastErrNo, "Chk_Enable_Master", gErrhandler.LastErrMsg
End Sub

Private Sub Check_DocStatus(ByVal sDocStatus As String)
On Error GoTo ErrHandle
   If sDocStatus = CONST_DOC_STATUS_C Or sDocStatus = CONST_DOC_STATUS_W Then  ' ปิด
      cmdEdit.enabled = False
      cmdDelete.enabled = False
   End If
      
   Select Case sDocStatus
      Case CONST_DOC_STATUS_O
         cmdCloseDoc.Visible = True
         cmdCancelCloseDoc.Visible = False
         
      Case CONST_DOC_STATUS_W
         cmdCloseDoc.Visible = False
         cmdCancelCloseDoc.Visible = False
         
      Case CONST_DOC_STATUS_C
         Select Case s_SUB_STATUS
            Case "P", "X"
               cmdCloseDoc.Visible = False
               cmdCancelCloseDoc.Visible = True
            Case Else
               cmdCloseDoc.Visible = False
               cmdCancelCloseDoc.Visible = False
         End Select
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Check_DocStatus")
   Err.Raise gErrhandler.LastErrNo, "Check_DocStatus", gErrhandler.LastErrMsg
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
   stbDetail.Selected(0) = True
   stbDetail.Visible = True
   stbDeal.Selected(0) = True
   stbDeal.Visible = False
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
      mScreenDetailMode.Mode = Initial
      cmdSave.enabled = True
      cmdCancel.enabled = True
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
            Else
               chkDetailRemark.value = 0
            End If
            Call Chk_Enable_Cmd_Detail
            Call FillData
            Call ControlEditDetail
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
   Dim flag_opt As Boolean
   Dim flagAnn As Boolean
   
   If Not mLock.LockUI Then
      Exit Sub
   End If

'   If Not CBool(mCanEDIT) Then
'      Call GetResMsg(0, "เลขที่ประกาศนี้ มีผลการขายทอดตลาดแล้ว ไม่สามารถแก้ไขได้", , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      GoTo BEFORE_EXIT
'   End If
   flag_opt = optBidType(0).value
   flagAnn = optAnnType(0).value
   mScreenMasterMode.Mode = Edit
   mScreenDetailMode.Mode = Initial
   Call bSetUI(mScreenMasterMode.Mode)
   If flag_opt Then
      optBidType(0).value = True
   Else
      optBidType(1).value = True
   End If
   
   If flagAnn Then
      optAnnType(0).value = True
   Else
      optAnnType(1).value = True
   End If
   
   Call Chk_Enable_Cmd_Detail
   Call FillData
   mEDocNo = Trim$(txtDoc_No.Text)
   
   Call ControlEditDetail(CBool(mCanCANCEL))
   
   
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
   Dim bCanCancel As Boolean
   bCanCancel = False
   If mCArray.ItemCount > 0 Then
      txtTime_Year.Text = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_TIMES_YEAR))
      txtTime_Year.tag = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_APPROVE_ID))
      sMachine = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_DOH_NO))
      sMachineID = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_DOH_ID))
      txtDoh_No.Text = sMachine
      txtDoh_No.tag = sMachineID
      txtDoh_Name.Text = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_DOH_NAME))
      Call FillTotalPriceSale
      txtPrice_Sale.Text = Format_Number(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_PRICE_SALES), 2, True)
      If gCurrBudgetEquipType = gBudgetEquipType.Gov_Code Then
         txtEstimate_Value.Text = Format_Number(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_ESTIMATE_VALUE), 2, True)
      Else
         txtEstimate_Value.Text = Format_Number(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_PRESENT_VALUE), 2, True)
      End If
      txtPrice_Min.Text = Format_Number(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_PRICE_MIN), 2, True)
      txtPriceInsurance.Text = Format_Number(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_PRICE_INSURANCE), 2, True)
      txtgridRemark.Text = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_REMARK))
      txtEstimate_Value.tag = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_JN2_ID))
      txtCANCEL_ANN_REASON.Text = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_CANCEL_ANN_REASON))
      txtLAST_EST_PRICE_MIN.Text = Format_Number(Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_LAST_EST_PRICE_MIN)), 2, True)

      If (Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_CANCEL_ANN_FLAG)) = CONST_Y) Then
         chkCancelDetail.value = 1
      Else
         chkCancelDetail.value = 0
      End If

'      bCanCancel = (Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_CAN_CANCEL)) = CONST_Y)
'
'      Select Case mScreenMasterMode.Mode
'         Case Initial
'            Call Lock_ForEdit(False, False)
'         Case Add
'            Call Lock_ForEdit(True, True, False)
'         Case Edit
'            Call Lock_ForEdit(True And CBool(bCanCancel), True, False)
'      End Select
   Else
      Call ClearData_Detail
'      If mScreenMasterMode.Mode <> Initial Then
'         Call Lock_ForEdit(False, True)
'      Else
'         Call Lock_ForEdit(False, False)
'      End If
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
   txtDoh_No.tag = ""
   txtDoh_Name.Text = ""
   Call FillTotalPriceSale(True)
   txtPrice_Sale.Text = ""
   txtEstimate_Value.Text = ""
   txtEstimate_Value.tag = ""
   txtLAST_EST_PRICE_MIN.Text = ""
   txtPrice_Min.Text = ""
   txtPriceInsurance.Text = ""
   txtgridRemark.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearData_Detail")
   Err.Raise gErrhandler.LastErrNo, "ClearData_Detail", gErrhandler.LastErrMsg
End Sub

Private Sub Lock_ForEdit(blnLock As Boolean, ByVal EnabledCmdAdd As Boolean, Optional ByVal blnFind As Boolean = True)
On Error GoTo ErrHandle
   cmdAddDetail.enabled = EnabledCmdAdd And CBool(mCanCANCEL)
   If Not blnLock Then
      cmdDeleteDetail.enabled = False
      cmdEditDetail.enabled = False
      txtPrice_Min.Locked = True: txtPrice_Min.TabStop = False
      txtPriceInsurance.Locked = True: txtPriceInsurance.TabStop = False
      txtgridRemark.Locked = True: txtgridRemark.TabStop = False
   Else
      cmdDeleteDetail.enabled = True And CBool(mCanCANCEL)
      cmdEditDetail.enabled = True
      txtPrice_Min.Locked = False: txtPrice_Min.TabStop = True
      txtPriceInsurance.Locked = False: txtPriceInsurance.TabStop = True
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
      GoTo BEFORE_EXIT
   End If
   If blncmdAdd Then
      If mCArray.FindItem(CONST_DOH_NO, Trim$(txtDoh_No.Text)) <> 0 Then
         Call GetResMsg(0, GetMsg(Duplicate_Data, "หมายเลขเครื่องจักรกล"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         stbDetail.Selected(0) = True
         stbDeal.Selected(0) = True
         GoTo BEFORE_EXIT
      End If
   End If
   If Trim$(txtPrice_Min.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ราคาประเมินขั้นต่ำ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Selected(0) = True
      stbDeal.Selected(0) = True
      If txtPrice_Min.Visible And txtPrice_Min.enabled Then txtPrice_Min.SetFocus
      GoTo BEFORE_EXIT
   Else
      If Not CheckNumberFloating(txtPrice_Min.Text, gConstFormat_16Digit) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "ราคาประเมินขั้นต่ำ", " [ตัวเลขทศนิยม 14,2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         stbDetail.Selected(0) = True
         stbDeal.Selected(0) = True
         If txtPrice_Min.Visible And txtPrice_Min.enabled Then txtPrice_Min.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

   If Trim$(txtPriceInsurance.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "จำนวนเงินหลักประกัน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Selected(0) = True
      stbDeal.Selected(0) = True
      If txtPriceInsurance.Visible And txtPriceInsurance.enabled Then txtPriceInsurance.SetFocus
      GoTo BEFORE_EXIT
   Else
      If Not CheckNumberFloating(txtPriceInsurance.Text, gConstFormat_16Digit) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "จำนวนเงินหลักประกัน", " [ตัวเลขทศนิยม 14,2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         stbDetail.Selected(0) = True
         stbDeal.Selected(0) = True
         If txtPriceInsurance.Visible And txtPriceInsurance.enabled Then txtPriceInsurance.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

'   If Trim$(txtPrice_Min.Text) > Trim$(txtPriceInsurance.Text) Then
'      Call GetResMsg(0, GetMsg(Invalid_Lower, "จำนวนเงินหลักประกัน", "ราคาประเมินขั้นต่ำ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      stbDetail.Selected(0) = True
'      stbDeal.Selected(0) = True
'      If txtPriceInsurance.Visible And txtPriceInsurance.enabled Then txtPriceInsurance.SetFocus
'      GoTo BEFORE_EXIT
'   End If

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
   pData(CONST_PRICE_MIN) = Format_Number(Trim$(txtPrice_Min.Text), 2, True)
   pData(CONST_PRICE_INSURANCE) = Format_Number(Trim$(txtPriceInsurance.Text), 2, True)
   pData(CONST_PRICE_SALES) = Format_Number(Trim$(txtPrice_Sale.Text), 2, True)
   pData(CONST_REMARK) = Trim$(txtgridRemark.Text)
   If gCurrBudgetEquipType = gBudgetEquipType.Gov_Code Then
      pData(CONST_ESTIMATE_VALUE) = Format_Number(Trim$(txtEstimate_Value.Text), 2, True)
   Else
      pData(CONST_PRESENT_VALUE) = Format_Number(Trim$(txtEstimate_Value.Text), 2, True)
   End If
   pData(CONST_DOH_ID) = Trim$(txtDoh_No.tag)
   pData(CONST_JN2_ID) = Trim$(txtEstimate_Value.tag)
   pData(CONST_CAN_CANCEL) = mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_CAN_CANCEL)
   pData(CONST_REC_BAIL) = mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_REC_BAIL)
   
   If chkCancelDetail.value = 1 Then
      pData(CONST_CANCEL_ANN_FLAG) = CONST_Y
      If pData(CONST_CAN_CANCEL) <> "C" Then
         If pData(CONST_REC_BAIL) = "Y" And optAnnType(1).value Then
            pData(CONST_STATUS) = CONST_Y_BAIL_DETAIL
         Else
            pData(CONST_STATUS) = CONST_Y_DETAIL
         End If
      Else
         pData(CONST_STATUS) = mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_STATUS)
      End If
   Else
       pData(CONST_CANCEL_ANN_FLAG) = CONST_N
       If pData(CONST_CAN_CANCEL) = "Y" And pData(CONST_REC_BAIL) = "N" Then
         pData(CONST_STATUS) = CONST_N_DETAIL
      ElseIf pData(CONST_CAN_CANCEL) = "N" Or pData(CONST_CAN_CANCEL) = "Y" And pData(CONST_REC_BAIL) = "Y" Then
         pData(CONST_STATUS) = CONST_BAIL_DETAIL
      Else
         pData(CONST_STATUS) = mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_STATUS)
      End If
   End If
   pData(CONST_CANCEL_ANN_REASON) = Trim$(txtCANCEL_ANN_REASON.Text)
   If blnAdd Then

      pData(CONST_NO) = grdEX.ItemCount + 1
      pData(CONST_DISPOSAL_D_ID) = ""
      pData(CONST_DISPOSAL_ID) = ""
      mCArray.Add pData
      mCGridEx.Rebind
      grdEX.Row = grdEX.ItemCount
   Else
      iRow = grdEX.RowIndex(grdEX.Row)
      'mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_TIMES_YEAR) = pData(CONST_TIMES_YEAR)
      'mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_APPROVE_ID) = pData(CONST_APPROVE_ID)
      'mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_DOH_NO) = pData(CONST_DOH_NO)
      'mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_DOH_NAME) = pData(CONST_DOH_NAME)
      mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_PRICE_MIN) = Format_Number(pData(CONST_PRICE_MIN), 2, True)
      mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_PRICE_INSURANCE) = Format_Number(pData(CONST_PRICE_INSURANCE), 2, True)
      mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_PRICE_SALES) = Format_Number(pData(CONST_PRICE_SALES), 2, True)
      mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_REMARK) = pData(CONST_REMARK)
      mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_STATUS) = pData(CONST_STATUS)
      mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_CANCEL_ANN_FLAG) = pData(CONST_CANCEL_ANN_FLAG)
      mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_CANCEL_ANN_REASON) = pData(CONST_CANCEL_ANN_REASON)
      'mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_ESTIMATE_VALUE) = Format_Number(pData(CONST_ESTIMATE_VALUE), 2, True)
      'mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_DOH_ID) = pData(CONST_DOH_ID)
      'mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_JN2_ID) = pData(CONST_JN2_ID)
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
   ElseIf Index = 1 Then
      Call ShowPopUpOrg_Addresss(MskAddress, txtDescAdderss)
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

Private Sub ShowPopUpOrg_Addresss(mskAd As MaskEdBox, txtAdd As SmartTextBox)
On Error GoTo ErrHandle
   Dim frm As frmEMSS815
   Dim sOrgCode As String
   Set frm = New frmEMSS815
   frm.gAMPHUR_LEVEL = "Y"
   frm.gService_Type = gUser.Org_Level
   frm.gService_Option = gOrgIntType.Internal
   frm.gWITH_IN_ORG_LOGIN = FLAG_N
   frm.gINCLUDE_SUB_ORG = FLAG_Y
   frm.gCase = gConstCaseE8_EMSS805
   frm.gSCREEN_ID = "EMSS815"
   frm.gTITLE_NAME = "ค้นหาหน่วยงาน"
   frm.show vbModal
   If Not frm.SelectCancel Then
      sOrgCode = frm.gORG_CODE
      sOrgCode = sOrgCode & "-" & frm.gORG_SUBCODE
      mskAd.Text = sOrgCode
      mskAd.tag = frm.gORG_ID
      txtAdd.Text = frm.gOrg_Name
      mLock.UnlockUI
      If mskAd.enabled Then mskAd.SetFocus
   End If
   Unload frm
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOrg_Addresss")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
End Sub

Private Sub ShowPopUpTime()
On Error GoTo ErrHandle
   Dim frm As frmEMSS827
   Dim pData() As String
   Dim i As Long
   Dim n As Long
   Set frm = New frmEMSS827
   frm.in_DISPOSAL_METHOD_ID = gConstDISPOSAL_METHOD_ID_1
   frm.in_DISPOSAL_ID = txtDoc_No.tag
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

'            If frm.out_FLAG_HAVE_DIS(i) = "Y" Then
'               Call GetResMsg(0, "หมายเลขเครื่องจักรกล " & frm.out_DOH_NO(i) & " ถูกนำมาประกาศขายทอดตลาดแล้ว ", , vbExclamation, MSG_TITLE_EXCLAMATION)
'               mCArray.Clear
'               grdEX.Rebind
'               GoTo BEFORE_EXIT
'            End If

            n = n + 1
            ReDim pData(0 To CONST_COL_COUNT - 1)
            pData(CONST_NO) = mCArray.ItemCount + 1
            pData(CONST_DISPOSAL_D_ID) = ""
            pData(CONST_DISPOSAL_ID) = ""
            pData(CONST_TIMES_YEAR) = frm.out_TIMES_NO(i) & "/" & frm.out_BUDGET_YEAR(i)
            pData(CONST_APPROVE_ID) = frm.out_APPROVE_ID(i)
            pData(CONST_DOH_NO) = frm.out_DOH_NO(i)
            pData(CONST_DOH_NAME) = frm.out_DOH_NAME(i)
            pData(CONST_PRICE_MIN) = ""
            pData(CONST_PRICE_INSURANCE) = ""
            pData(CONST_PRICE_SALES) = ""
            pData(CONST_ESTIMATE_VALUE) = Format_Number(frm.out_VALUE_FINANCE_MINISTRY(i), 2, True)
            pData(CONST_DOH_ID) = frm.out_DOH_ID(i)
            pData(CONST_JN2_ID) = frm.out_JN2_ID(i)
            pData(CONST_LAST_EST_PRICE_MIN) = frm.out_LAST_EST_PRICE_MIN(i)
            pData(CONST_PRESENT_VALUE) = Format_Number(frm.out_PRESENT_VALUE(i), 2, True)
            pData(CONST_CAN_CANCEL) = "Y"

            mCArray.Add pData
         End If
      End If
   Next
   
   If n > 0 Then
      '' ===  Hilight first new record
      mCGridEx.Rebind
      grdEX.Row = grdEX.ItemCount - n + 1
      Call FillData
      Call ControlEditDetail
   Else
      '' ===  Hilight existed record that matched with first selected DOH_NO
      Dim Index As Long
      For i = 0 To frm.ItemCount - 1
         If frm.isChecked(i) Then
            Index = mCArray.FindItem(CONST_DOH_NO, frm.out_DOH_NO(i))
            If Index <> 0 Then
               grdEX.Row = Index
               Call FillData
               Call ControlEditDetail
               Exit For
            End If
         End If
      Next
       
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
   Dim ErrCode As Long
   Dim FrmPopUp As frmEMSS841
   Set FrmPopUp = New frmEMSS841
   FrmPopUp.gDISPOSAL_METHOD_ID = gConstDISPOSAL_METHOD_ID_1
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
      s_DOC_STATUS = FrmPopUp.gDOC_STATUS
      Unload FrmPopUp
      Me.MousePointer = 11
      Screen.MousePointer = 11
      Call bSetUI(mScreenMasterMode.Mode)
      txtDoc_No.Text = s_DOC_NO
      txtDoc_No.tag = s_DISPOSAL_ID
      If Not LoadData(ErrCode, "S", s_DISPOSAL_ID, blnNotEditData) Then GoTo BEFORE_EXIT
      Call Chk_Enable_Master(ErrCode)
      If ErrCode <> RET_DATA_NOT_FOUND Then
         Call Check_DocStatus(Trim$(txtYear.tag))
      End If
      Call FillData
      If ErrCode <> RET_DATA_NOT_FOUND Then
         txtYear.Text = s_BUDGET_YEAR
         If s_DOC_DATE <> "" Then
            MskDate(0).Text = s_DOC_DATE
         Else
            MskDate(0).Text = gConstMskDate
         End If
         txtDoc_No.tag = s_DISPOSAL_ID
         txtCreate_User.Text = s_CREATE_USER
         txtCreate_DateTime.Text = s_CREATE_DATETIME
         txtUpdate_User.Text = s_UPDATE_USER
         txtUpdate_DateTime.Text = s_UPDATE_DATETIME
         'Call CheckNotEditData(blnNotEditData)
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

Private Function Validate_Master() As Boolean
On Error GoTo ErrHandle
   Dim cls As clsValidateCboOfficer
   Dim sTempDisDate As String
   Dim sTempBefDate As String
   Dim strCommDup As String
   Set cls = New clsValidateCboOfficer

   Validate_Master = False

   If Trim$(txtDoc_No.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "เลขที่ประกาศ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtDoc_No.enabled Then txtDoc_No.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not Validate_Year(txtYear, True) Then
      mLock.UnlockUI
      txtYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   If MskDate(0).Text <> gConstMskDate Then
      If Not Validate_Date(MskDate(0).Text, False, , "วันที่ปิดประกาศ", , False) Then
         mLock.UnlockUI
         If MskDate(0).enabled Then MskDate(0).SetFocus
         GoTo BEFORE_EXIT
      End If

      If Not Validate_Date_InBudgetYear(MskDate(0).Text, txtYear.Text) Then
         mLock.UnlockUI
         If MskDate(0).enabled Then MskDate(0).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

   If MskDate(0).Text <> gConstMskDate Then
      sTempDisDate = Replace(DateDMY2YMD(MskDate(0).Text), "-", "")
      sTempBefDate = Replace(DateDMY2YMD(sJN1DocDate), "-", "")
      If val(sTempBefDate) > val(sTempDisDate) Then
         Call GetResMsg(0, "วันที่ปิดประกาศ ต้องไม่น้อยกว่า วันที่จัดทำ จน.1 (" & sJN1DocDate & ")", , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If MskDate(0).enabled Then MskDate(0).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not CheckDataInGrid Then GoTo BEFORE_EXIT
   
   If chkDetailRemark.value = 1 And Len(Trim(txtDetailRemark.Text)) = 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, "หมายเหตุรวม"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call CtrlSetFocus(txtDetailRemark)
      GoTo BEFORE_EXIT
   End If

   If Trim$(cboCommittee_min1.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ประธานคณะกรรมการประเมินราคาขั้นต่ำ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Selected(1) = True
      stbDeal.Selected(1) = True
      If cboCommittee_min1.Visible And cboCommittee_min1.enabled Then cboCommittee_min1.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Trim$(txtPosition_1.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่งประธานคณะกรรมการประเมินราคาขั้นต่ำ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Selected(1) = True
      stbDeal.Selected(1) = True
      If txtPosition_1.Visible And txtPosition_1.enabled Then txtPosition_1.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Trim$(cboCommittee_min2.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "กรรมการประเมินราคาขั้นต่ำ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Selected(1) = True
      stbDeal.Selected(1) = True
      If cboCommittee_min2.Visible And cboCommittee_min2.enabled Then cboCommittee_min2.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(cboCommittee_min1.Text) = Trim$(cboCommittee_min2.Text) Then
      Call GetResMsg(0, "ข้อมูลไม่ถูกต้องชื่อประธานคณะกรรมการ และ กรรมการประเมินราคาขั้นต่ำซ้ำ", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Selected(1) = True
      stbDeal.Selected(1) = True
      If cboCommittee_min2.Visible And cboCommittee_min2.enabled Then cboCommittee_min2.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtPosition_2.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่งกรรมการประเมินราคาขั้นต่ำ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Selected(1) = True
      stbDeal.Selected(1) = True
      If txtPosition_2.Visible And txtPosition_2.enabled Then txtPosition_2.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(cboCommittee_min3.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "กรรมการประเมินราคาขั้นต่ำ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Selected(1) = True
      stbDeal.Selected(1) = True
      If cboCommittee_min3.Visible And cboCommittee_min3.enabled Then cboCommittee_min3.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Trim$(cboCommittee_min1.Text) = Trim$(cboCommittee_min3.Text) Then
      Call GetResMsg(0, "ข้อมูลไม่ถูกต้องชื่อประธานคณะกรรมการ และ กรรมการประเมินราคาขั้นต่ำซ้ำ", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Selected(1) = True
      stbDeal.Selected(1) = True
      If cboCommittee_min3.Visible And cboCommittee_min3.enabled Then cboCommittee_min3.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Trim$(cboCommittee_min2.Text) = Trim$(cboCommittee_min3.Text) Then
      Call GetResMsg(0, "ข้อมูลไม่ถูกต้องชื่อกรรมการประเมินราคาขั้นต่ำซ้ำ", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Selected(1) = True
      stbDeal.Selected(1) = True
      If cboCommittee_min3.Visible And cboCommittee_min3.enabled Then cboCommittee_min3.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtPosition_3.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่งกรรมการประเมินราคาขั้นต่ำ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Selected(1) = True
      stbDeal.Selected(1) = True
      If txtPosition_3.Visible And txtPosition_3.enabled Then txtPosition_3.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Trim$(cboCommittee_Sale1.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ประธานคณะกรรมการขายทอดตลาด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Selected(1) = True
      stbDeal.Selected(1) = True
      If cboCommittee_Sale1.Visible And cboCommittee_Sale1.enabled Then cboCommittee_Sale1.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If (Trim$(txtPositionSale1.Text) = "") Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่งประธานคณะกรรมการขายทอดตลาด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtPositionSale1.Visible And txtPositionSale1.enabled Then txtPositionSale1.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Trim$(cboCommittee_Sale2.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "กรรมการขายทอดตลาด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Selected(1) = True
      stbDeal.Selected(1) = True
      If cboCommittee_Sale2.Visible And cboCommittee_Sale2.enabled Then cboCommittee_Sale2.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(cboCommittee_Sale1.Text) = Trim$(cboCommittee_Sale2.Text) Then
      Call GetResMsg(0, "ข้อมูลไม่ถูกต้องชื่อประธานคณะกรรมการ และ กรรมการขายทอดตลาดซ้ำ", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Selected(1) = True
      stbDeal.Selected(1) = True
      If cboCommittee_Sale2.Visible And cboCommittee_Sale2.enabled Then cboCommittee_Sale2.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If (Trim$(txtPositionSale2.Text) = "") Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่งกรรมการขายทอดตลาด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtPositionSale2.Visible And txtPositionSale2.enabled Then txtPositionSale2.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Trim$(cboCommittee_Sale3.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "กรรมการขายทอดตลาด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Selected(1) = True
      stbDeal.Selected(1) = True
      If cboCommittee_Sale3.Visible And cboCommittee_Sale3.enabled Then cboCommittee_Sale3.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(cboCommittee_Sale1.Text) = Trim$(cboCommittee_Sale3.Text) Then
      Call GetResMsg(0, "ข้อมูลไม่ถูกต้องชื่อประธานคณะกรรมการ และ กรรมการขายทอดตลาดซ้ำ", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Selected(1) = True
      stbDeal.Selected(1) = True
      If cboCommittee_Sale3.Visible And cboCommittee_Sale3.enabled Then cboCommittee_Sale3.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Trim$(cboCommittee_Sale2.Text) = Trim$(cboCommittee_Sale3.Text) Then
      Call GetResMsg(0, "ข้อมูลไม่ถูกต้องชื่อกรรมการขายทอดตลาดซ้ำ", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Selected(1) = True
      stbDeal.Selected(1) = True
      If cboCommittee_Sale3.Visible And cboCommittee_Sale3.enabled Then cboCommittee_Sale3.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If (Trim$(txtPositionSale3.Text) = "") Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่งกรรมการขายทอดตลาด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtPositionSale3.Visible And txtPositionSale3.enabled Then txtPositionSale3.SetFocus
      GoTo BEFORE_EXIT
   End If
   

   strCommDup = ""
   If CheckCommitteeMinSaleDup(strCommDup) Then
      Call GetResMsg(0, strCommDup, , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Selected(1) = True
      stbDeal.Selected(1) = True
      If cboCommittee_Sale3.Visible And cboCommittee_Sale3.enabled Then cboCommittee_Sale3.SetFocus
      GoTo BEFORE_EXIT
   ElseIf strCommDup <> "" Then
      Call GetResMsg(0, strCommDup, , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      stbDetail.Selected(1) = True
      stbDeal.Selected(1) = True
      If cboCommittee_min1.Visible And cboCommittee_min1.enabled Then cboCommittee_min1.SetFocus
      GoTo BEFORE_EXIT
   End If

   If MskDate(1).Text <> gConstMskDate Then
      If Not Validate_Date(MskDate(1).Text, True, , "ประมูลในวันที่", True, False) Then
         mLock.UnlockUI
         stbDetail.Selected(2) = True
         If MskDate(1).enabled Then MskDate(1).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

   Call cls.AddCombo(cboCommittee_min1)
   Call cls.AddCombo(cboCommittee_min2)
   Call cls.AddCombo(cboCommittee_min3)

   Call cls.AddCombo(cboCommittee_Sale1)
   Call cls.AddCombo(cboCommittee_Sale2)
   Call cls.AddCombo(cboCommittee_Sale3)

   Call cls.AddCombo(cboDocName1)
   Call cls.AddCombo(cboSignName)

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
   Dim s As String
   Dim z As String
   Dim i As Long
   Dim sMsg As String
   Dim sAnnType As Boolean
   Dim annAmt As String
   CheckDataInGrid = False
   sAnnType = optAnnType(1).value
   
   
      If mCArray.ItemCount < 1 Then
         Call GetResMsg(0, GetMsg(Require_Data_InGrid, "รายละเอียดเครื่องจักรกล"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         stbDetail.Selected(0) = True
         stbDeal.Selected(0) = True
         If grdEX.Visible And grdEX.enabled Then grdEX.SetFocus
         GoTo BEFORE_EXIT
      End If
      
      For i = 1 To mCArray.ItemCount
         s = Trim$(mCArray.data(i, CONST_PRICE_MIN))
         If Len(s) = 0 Then
            Call GetResMsg(0, GetMsg(Missing_Data, "ราคาประเมินขั้นต่ำ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            stbDetail.Selected(0) = True
            stbDeal.Selected(0) = True
            grdEX.Row = i - 1
            If grdEX.Visible And grdEX.enabled Then grdEX.SetFocus
            txtPrice_Min.SetFocus
            GoTo BEFORE_EXIT
         End If

         If val(s) = 0 Then
            sMsg = "หมายเลขเครื่องจักร " & mCArray.data(i, CONST_DOH_NO) & " "
            Call GetResMsg(0, sMsg & " ข้อมูลไม่ถูกต้อง ราคาประเมินขั้นต่ำ ต้องมีค่ามากกว่า 0 ", , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            stbDetail.Selected(0) = True
            stbDeal.Selected(0) = True
            grdEX.Row = i - 1
            If grdEX.Visible And grdEX.enabled Then grdEX.SetFocus
            txtPrice_Min.SetFocus
            GoTo BEFORE_EXIT
         End If

         If Not CheckNumberFloating(txtPrice_Min.Text, gConstFormat_16Digit) Then
            Call GetResMsg(0, GetMsg(Invalid_Data, "ราคาประเมินขั้นต่ำ", " [ตัวเลขทศนิยม 14,2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            stbDetail.Selected(0) = True
         stbDeal.Selected(0) = True
            grdEX.Row = i - 1
            If txtPrice_Min.Visible And txtPrice_Min.enabled Then txtPrice_Min.SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If sAnnType Then 'กรณีขายแยก
             annAmt = Trim$(mCArray.data(i, CONST_PRICE_INSURANCE))
             If Len(annAmt) = 0 Then
                Call GetResMsg(0, GetMsg(Missing_Data, Label15.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
                mLock.UnlockUI
                stbDetail.Selected(0) = True
                stbDeal.Selected(0) = True
                grdEX.Row = i - 1
                If grdEX.Visible And grdEX.enabled Then grdEX.SetFocus
                txtPriceInsurance.SetFocus
                GoTo BEFORE_EXIT
             End If
    
             If val(annAmt) = 0 Then
                sMsg = "หมายเลขเครื่องจักร " & mCArray.data(i, CONST_DOH_NO) & " "
                Call GetResMsg(0, sMsg & " ข้อมูลไม่ถูกต้อง " & Label15.Caption & " ต้องมีค่ามากกว่า 0 ", , vbExclamation, MSG_TITLE_EXCLAMATION)
                mLock.UnlockUI
                stbDetail.Selected(0) = True
                stbDeal.Selected(0) = True
                grdEX.Row = i - 1
                If grdEX.Visible And grdEX.enabled Then grdEX.SetFocus
                txtPriceInsurance.SetFocus
                GoTo BEFORE_EXIT
             End If
    
             If Not CheckNumberFloating(txtPriceInsurance.Text, gConstFormat_16Digit) Then
                Call GetResMsg(0, GetMsg(Invalid_Data, Label15.Caption, " [ตัวเลขทศนิยม 14,2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
                mLock.UnlockUI
                stbDetail.Selected(0) = True
             stbDeal.Selected(0) = True
                grdEX.Row = i - 1
                If txtPriceInsurance.Visible And txtPriceInsurance.enabled Then txtPriceInsurance.SetFocus
                GoTo BEFORE_EXIT
             End If
         End If
         
      Next
      
   CheckDataInGrid = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckDataInGrid")
   Err.Raise gErrhandler.LastErrNo, "CheckDataInGrid", gErrhandler.LastErrMsg
End Function

Private Function PrintReport(ErrCode As Long, ByVal pReportCode As String) As Boolean
On Error GoTo ErrHandle
   Dim clsReport As clsReport
   PrintReport = False
   Set clsReport = New ClsRptEMSF852
   Load frmPreview
   Set clsReport.VSPrinter = frmPreview.mSVSP
   Call clsReport.AddParam(gUser.ORG_ID, "ORG_ID")
   Call clsReport.AddParam(gCurrBudgetEquipType, "BUDGET_EQUIP_TYPE")
   Call clsReport.AddParam(Trim$(txtDoc_No.Text), "DOC_NO")
   Call clsReport.AddParam("E", "SERVICE_OPTION")
   Call clsReport.AddParam("1", "DISPOSAL_METHOD_ID")
   Call clsReport.AddParam(pReportCode, "REPORT_CODE")
   Call clsReport.AddParam(GetServerUserDate(True), "DATETIME")
   If Not clsReport.Previews(ErrCode) Then GoTo BEFORE_EXIT
   PrintReport = True
BEFORE_EXIT:
   Set clsReport = Nothing
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintReport")
   Err.Raise gErrhandler.LastErrNo, "PrintReport", gErrhandler.LastErrMsg
End Function

Private Sub cmdCloseDoc_Click()
On Error GoTo ErrHandle
   Dim ErrCode As Long
   Dim blnNotEditData As Boolean
   Dim sDocNo As String

   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not Validate_Date(MskDate(0).Text, True, , lblStampDate.Caption, , False) Then
      If MskDate(0).enabled Then MskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If

   sDocNo = txtDoc_No.Text

   If MsgBox(GetMsg(Confirmation, cmdCloseDoc.Caption), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then GoTo BEFORE_EXIT
   If Not Close_ToDB Then GoTo BEFORE_EXIT
   
   txtDoc_No.Text = sDocNo
   If Not LoadData(ErrCode, "E", sDocNo, blnNotEditData) Then GoTo BEFORE_EXIT
   Call Chk_Enable_Master(ErrCode)
   If ErrCode <> RET_DATA_NOT_FOUND Then
      Call Check_DocStatus(Trim$(txtYear.tag))
   End If
   Call FillData

   mLock.UnlockUI
   stbDetail.Selected(0) = True
   stbDeal.Selected(0) = True
   If txtDoc_No.enabled Then txtDoc_No.SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCloseDoc_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancelCloseDoc_Click()
On Error GoTo ErrHandle
   Dim ErrCode As Long
   Dim blnNotEditData As Boolean
   Dim sDocNo As String

   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not Validate_Date(MskDate(0).Text, True, , lblStampDate.Caption, , False) Then
      If MskDate(0).enabled Then MskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If

   sDocNo = txtDoc_No.Text

   If MsgBox(GetMsg(Confirmation, cmdCancelCloseDoc.Caption), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then GoTo BEFORE_EXIT
   If Not Close_ToDB(True) Then GoTo BEFORE_EXIT
   
   txtDoc_No.Text = sDocNo
   If Not LoadData(ErrCode, "E", sDocNo, blnNotEditData) Then GoTo BEFORE_EXIT
   Call Chk_Enable_Master(ErrCode)
   If ErrCode <> RET_DATA_NOT_FOUND Then
      Call Check_DocStatus(Trim$(txtYear.tag))
   End If
   Call FillData

   mLock.UnlockUI
   stbDetail.Selected(0) = True
   stbDeal.Selected(0) = True
   If txtDoc_No.enabled Then txtDoc_No.SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelCloseDoc_Click")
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
   If Not PrintReport(ErrCode, "EMSF853") Then GoTo BEFORE_EXIT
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

Private Sub cmdPrintMin_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim ErrCode As Long
   If Not PrintReport(ErrCode, "EMSF852") Then GoTo BEFORE_EXIT
   Call Openform_Child(frmPreview, frmMain.hwnd, True)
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
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim mVSP As SVSP
   Dim sDataPayOut As clsPayOut
   Dim mDohNos As String
   Dim mAnnErnAmt As Dictionary
   Dim mReport As ClsRptEMSF804
   Set mReport = New ClsRptEMSF804

   Set sDataPayOut = New clsPayOut
   Set mAnnErnAmt = New Dictionary

   Call initEQPayOut(sDataPayOut, txtDoc_No.tag, mDohNos, mAnnErnAmt)

   mReport.C_FORM_NUMBER = "EMSF804"

   Load frmPreview
   Set mVSP = frmPreview.mSVSP
   Set mReport.SetVsp = mVSP
'sDataPayOut.Inform = "เรื่อง ขายทอดตลาด รถยนตร์ปิคอัพ"
   Set mReport.SetNoteHeader = sDataPayOut
'   Set mReport.setAnnErnAmt = mAnnErnAmt
'   Let mReport.setAnnType = IIf(optAnnType(1).value = True, "D", "A")
'   Let mReport.setDohNo = mDohNos
   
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
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim blnNotEditData As Boolean
   Dim sDocNo As String
   Dim ErrCode As Long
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
   If Not LoadData(ErrCode, "E", sDocNo, blnNotEditData) Then GoTo BEFORE_EXIT
   Call Chk_Enable_Master(ErrCode)
   If ErrCode <> RET_DATA_NOT_FOUND Then
      Call Check_DocStatus(Trim$(txtYear.tag))
   End If
   Call FillData
   'Call CheckNotEditData(blnNotEditData)
   mLock.UnlockUI
   stbDetail.Selected(0) = True
   stbDeal.Selected(0) = True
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

Private Sub cmdSaveDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim mVSP As SVSP
   Dim sDataEQBefDisposal As clsEQBefDisposal
   Dim sDataNoteHeader As clsNoteHeader
   Dim mReport As ClsRptEMSF806
   Set mReport = New ClsRptEMSF806

   Set sDataEQBefDisposal = New clsEQBefDisposal
   Set sDataNoteHeader = New clsNoteHeader

   Call initEQBefDisposal(sDataEQBefDisposal, sDataNoteHeader, txtDoc_No.tag)

   mReport.C_FORM_NUMBER = "EMSF806"

   Dim frm As frmSelectNumType
   Set frm = New frmSelectNumType
   frm.show vbModal
   If Not frm.P_SELECTED Then GoTo BEFORE_EXIT
   mReport.C_THAI_NUMBER = frm.P_NUM_TYPE_THAI

   Load frmPreview
   Set mVSP = frmPreview.mSVSP
   Set mReport.SetVsp = mVSP
   Set mReport.SetEQBefDisposal = sDataEQBefDisposal
   Set mReport.SetNoteHeader = sDataNoteHeader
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

Private Sub initEQBefDisposal(ByRef sDataEQBefDisposal As clsEQBefDisposal, ByRef sDataNoteHeader As clsNoteHeader, ByRef sCode As String)
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim sData As String
   Dim mServiceName As String
   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", "S") Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "DISPOSAL_ID", sCode) Then GoTo BEFORE_EXIT

   mServiceName = "E8_GetEQBefDisposal"
   If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   If rcode <= 0 Then
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
      Call EndProgram
      GoTo BEFORE_EXIT
   End If
   sData = gSaSc.SASDGetValue(rcode, RET_CODE)
   If val(sData) = RET_DATA_NOT_FOUND Then
      Call GetResMsg(0, GetMsg(No_Data_Found, "เลขที่ประกาศ"), , vbInformation, MSG_TITLE_INFORMATION)
      GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSaSc.SASDGetValue(rcode, RET_MSG)
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If

   sDataNoteHeader.OrgName = SASDGetValue(gSaSc, rcode, "NOTE_ORG_PART") & " " & gUser.Org_Name
   sDataNoteHeader.OrgTel = gUser.Parent_Org_Tel
   sDataNoteHeader.DocNo = SASDGetValue(gSaSc, rcode, "DOC_NO")
   sDataNoteHeader.DocDate = SASDGetValue(gSaSc, rcode, "DOC_DATE")
   If sDataNoteHeader.DocDate <> "" Then
      If val(left$(sDataNoteHeader.DocDate, 4)) + 543 > 0 Then
         sDataNoteHeader.DocDate = val(Mid$(sDataNoteHeader.DocDate, 9, 2)) & " " & ShortMonthTH(val(Mid$(sDataNoteHeader.DocDate, 6, 2))) & " " & val(left$(sDataNoteHeader.DocDate, 4)) + 543
      End If
   End If
   sDataEQBefDisposal.NOTE_APPR_PROC_AMT = SASDGetValue(gSaSc, rcode, "NOTE_APPR_PROC_AMT")
'   sDataNoteHeader.Subject = "รายงานการแทงจำหน่ายครุภัณฑ์สำนักงานเสื่อมสภาพ จำนวน " & sDataEQBefDisposal.NOTE_APPR_PROC_AMT & "รายการ (โดยวิธีตกลงราคา)"
   sDataNoteHeader.Subject = Trim(SASDGetValue(gSaSc, rcode, "NOTE_SUBJECT"))
   sDataEQBefDisposal.NOTE_INFORM = Trim(SASDGetValue(gSaSc, rcode, "NOTE_INFORM"))

   sDataEQBefDisposal.NOTE_APPR_DESC = SASDGetValue(gSaSc, rcode, "NOTE_APPR_DESC")
   sDataEQBefDisposal.NOTE_APPR_DATE = Trim(SASDGetValue(gSaSc, rcode, "NOTE_APPR_DATE"))
   sDataEQBefDisposal.NOTE_APPR_PROC_DESC = Trim(SASDGetValue(gSaSc, rcode, "NOTE_APPR_PROC_DESC"))

   If sDataEQBefDisposal.NOTE_APPR_DATE <> "" Then
      If val(left$(sDataEQBefDisposal.NOTE_APPR_DATE, 4)) + 543 > 0 Then
         sDataEQBefDisposal.NOTE_APPR_DATE = val(Mid$(sDataEQBefDisposal.NOTE_APPR_DATE, 9, 2)) & " " & LongMonthTH(val(Mid$(sDataEQBefDisposal.NOTE_APPR_DATE, 6, 2))) & " " & val(left$(sDataEQBefDisposal.NOTE_APPR_DATE, 4)) + 543
      End If
   End If
   sDataEQBefDisposal.NOTE_APPR_PROC_DESC = Trim(SASDGetValue(gSaSc, rcode, "NOTE_APPR_PROC_DESC"))
   sDataEQBefDisposal.NOTE_COST_AMT = Format_Number(Trim(SASDGetValue(gSaSc, rcode, "NOTE_COST_AMT")), 2, True)
   sDataEQBefDisposal.NOTE_COST_AMT_TH = modUtil.ConvertBathtoString(val(Trim(SASDGetValue(gSaSc, rcode, "NOTE_COST_AMT"))))
   sDataEQBefDisposal.NOTE_BIDDER_NAME = Trim(SASDGetValue(gSaSc, rcode, "NOTE_BIDDER_NAME"))
   If sDataEQBefDisposal.NOTE_BIDDER_NAME = "" Then
      sDataEQBefDisposal.NOTE_BIDDER_NAME = "-"
   End If
   sDataEQBefDisposal.NOTE_BIDDER_NO = Trim(SASDGetValue(gSaSc, rcode, "NOTE_BIDDER_NO"))
   If sDataEQBefDisposal.NOTE_BIDDER_NO = "" Then
      sDataEQBefDisposal.NOTE_BIDDER_NO = "-"
   End If
   sDataEQBefDisposal.NOTE_BIDDER_MOO = Trim(SASDGetValue(gSaSc, rcode, "NOTE_BIDDER_MOO"))
   If sDataEQBefDisposal.NOTE_BIDDER_MOO = "" Then
      sDataEQBefDisposal.NOTE_BIDDER_MOO = "-"
   End If

   sDataEQBefDisposal.NOTE_BIDDER_ROAD = Trim(SASDGetValue(gSaSc, rcode, "NOTE_BIDDER_ROAD"))
   If sDataEQBefDisposal.NOTE_BIDDER_ROAD = "" Then
      sDataEQBefDisposal.NOTE_BIDDER_ROAD = "-"
   End If

   sDataEQBefDisposal.NOTE_BIDDER_TUMBON = Trim(SASDGetValue(gSaSc, rcode, "NOTE_BIDDER_TUMBON"))
   If sDataEQBefDisposal.NOTE_BIDDER_TUMBON = "" Then
      sDataEQBefDisposal.NOTE_BIDDER_TUMBON = "-"
   End If

   sDataEQBefDisposal.NOTE_BIDDER_AMPHUR = Trim(SASDGetValue(gSaSc, rcode, "NOTE_BIDDER_AMPHUR"))
   If sDataEQBefDisposal.NOTE_BIDDER_AMPHUR = "" Then
      sDataEQBefDisposal.NOTE_BIDDER_AMPHUR = "-"
   End If

   sDataEQBefDisposal.NOTE_BIDDER_PROVINCE = Trim(SASDGetValue(gSaSc, rcode, "NOTE_BIDDER_PROVINCE"))
   If sDataEQBefDisposal.NOTE_BIDDER_PROVINCE = "" Then
      sDataEQBefDisposal.NOTE_BIDDER_PROVINCE = "-"
   End If

   sDataEQBefDisposal.NOTE_BIDDER_PRICE = Format_Number(Trim(SASDGetValue(gSaSc, rcode, "NOTE_BIDDER_PRICE")), 2, True)
   sDataEQBefDisposal.NOTE_BIDDER_PRICE_TH = modUtil.ConvertBathtoString(val(SASDGetValue(gSaSc, rcode, "NOTE_BIDDER_PRICE")))

   If val(SASDGetValue(gSaSc, rcode, "NOTE_BIDDER_PRICE")) >= val(SASDGetValue(gSaSc, rcode, "NOTE_COST_AMT")) Then
      sDataEQBefDisposal.NOTE_COST_DIFF = "สูงกว่าราคาประเมินขั้นต่ำที่ตั้งไว้ " & Format_Number(val(SASDGetValue(gSaSc, rcode, "NOTE_BIDDER_PRICE")) - val(SASDGetValue(gSaSc, rcode, "NOTE_COST_AMT")) & " ", 2, True)
      sDataEQBefDisposal.NOTE_COST_STATE = " บาท (" & sDataEQBefDisposal.NOTE_BIDDER_PRICE & " - " & sDataEQBefDisposal.NOTE_COST_AMT & ") "
   ElseIf val(SASDGetValue(gSaSc, rcode, "NOTE_COST_AMT")) > val(SASDGetValue(gSaSc, rcode, "NOTE_BIDDER_PRICE")) Then
      sDataEQBefDisposal.NOTE_COST_DIFF = "ต่ำกว่าราคาประเมินขั้นต่ำที่ตั้งไว้ " & Format_Number(val(SASDGetValue(gSaSc, rcode, "NOTE_COST_AMT")) - val(SASDGetValue(gSaSc, rcode, "NOTE_BIDDER_PRICE")) & " ", 2, True)
      sDataEQBefDisposal.NOTE_COST_STATE = " บาท (" & sDataEQBefDisposal.NOTE_COST_AMT & " - " & sDataEQBefDisposal.NOTE_BIDDER_PRICE & ") "
   End If

   sDataEQBefDisposal.SIGN_NAME = SASDGetValue(gSaSc, rcode, "NOTE_SIGN_NAME")
   If sDataEQBefDisposal.SIGN_NAME <> "" Then
      sDataEQBefDisposal.SIGN_NAME = "(" & sDataEQBefDisposal.SIGN_NAME & ")"
   End If
   sDataEQBefDisposal.SIGN_POS = SASDGetValue(gSaSc, rcode, "NOTE_SIGN_POS")

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Sub
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Sub

Private Sub initEQPayOut(ByRef sDataNoteHeader As clsPayOut, ByRef sCode As String, ByRef pDohNos As String, ByRef pAnnErnAmt As Dictionary)
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim sData As String
   Dim sMskDate As String
   Dim mServiceName As String
   Dim Rowcount As Long
   Dim i As Long
   Dim mDohNos() As String

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", "S") Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "DISPOSAL_ID", sCode) Then GoTo BEFORE_EXIT

   mServiceName = "E8_GetEQBefDisposal"
   If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   If rcode <= 0 Then
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
      Call EndProgram
      GoTo BEFORE_EXIT
   End If
   sData = gSaSc.SASDGetValue(rcode, RET_CODE)
   If val(sData) = RET_DATA_NOT_FOUND Then
      Call GetResMsg(0, GetMsg(No_Data_Found, "เลขที่ประกาศ"), , vbInformation, MSG_TITLE_INFORMATION)
      GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSaSc.SASDGetValue(rcode, RET_MSG)
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If

   sDataNoteHeader.Inform = "เรื่อง " & SASDGetValue(gSaSc, rcode, "ANN_SUBJECT")
   sDataNoteHeader.DocNo = SASDGetValue(gSaSc, rcode, "DOC_NO")
   sDataNoteHeader.DocDate = SASDGetValue(gSaSc, rcode, "DOC_DATE")
   sMskDate = sDataNoteHeader.DocDate
   If sMskDate <> "" Then
      If val(left$(sDataNoteHeader.DocDate, 4)) + 543 > 0 Then
         sDataNoteHeader.DocDay = val(Mid$(sDataNoteHeader.DocDate, 9, 2))
         sDataNoteHeader.DocMonth = LongMonthTH(val(Mid$(sDataNoteHeader.DocDate, 6, 2)))
         sDataNoteHeader.DocYear = val(left$(sDataNoteHeader.DocDate, 4)) + 543
         sDataNoteHeader.DocDate = val(Mid$(sDataNoteHeader.DocDate, 9, 2)) & " " & ShortMonthTH(val(Mid$(sDataNoteHeader.DocDate, 6, 2))) & " " & val(left$(sDataNoteHeader.DocDate, 4)) + 543
      End If
   End If
   sDataNoteHeader.AnnType = SASDGetValue(gSaSc, rcode, "ANN_TYPE")
   sDataNoteHeader.SellObject = SASDGetValue(gSaSc, rcode, "ANN_WISH")
   sDataNoteHeader.Amt = Format_Number(SASDGetValue(gSaSc, rcode, "ANN_ERN_AMT"), 2, True)
   sDataNoteHeader.AmtTh = modUtil.ConvertBathtoString(val(SASDGetValue(gSaSc, rcode, "ANN_ERN_AMT")))
   sDataNoteHeader.OrgName = SASDGetValue(gSaSc, rcode, "ANN_SHOW_PLACE")
   sDataNoteHeader.InGovTimeBy = SASDGetValue(gSaSc, rcode, "ANN_SHOW_PLACE_BY")
   sDataNoteHeader.BidDate = SASDGetValue(gSaSc, rcode, "ANN_AUCTION_DATETIME")

   sMskDate = sDataNoteHeader.BidDate
   If sMskDate <> "" Then
      If val(left$(sDataNoteHeader.BidDate, 4)) + 543 > 0 Then
         sDataNoteHeader.BidDay = val(Mid$(sDataNoteHeader.BidDate, 9, 2))
         sDataNoteHeader.BidMonth = LongMonthTH(val(Mid$(sDataNoteHeader.BidDate, 6, 2)))
         sDataNoteHeader.BidYear = val(left$(sDataNoteHeader.BidDate, 4)) + 543
         sDataNoteHeader.BidDate = val(Mid$(sDataNoteHeader.BidDate, 9, 2)) & " " & ShortMonthTH(val(Mid$(sDataNoteHeader.BidDate, 6, 2))) & " " & val(left$(sDataNoteHeader.BidDate, 4)) + 543
      End If
      sMskDate = Trim$(Mid$(sMskDate, 12, 5))
      If sMskDate <> "" Then
         If Trim$(Mid$(sMskDate, 3, 1)) = ":" Then
            sDataNoteHeader.BidTime = sMskDate
         End If
      End If
   End If

   sDataNoteHeader.BidPlace = SASDGetValue(gSaSc, rcode, "ANN_AUCTION_PLACE")
   sDataNoteHeader.SIGN_NAME = SASDGetValue(gSaSc, rcode, "ANN_SIGN_NAME")
   If sDataNoteHeader.SIGN_NAME <> "" Then
      sDataNoteHeader.SIGN_NAME = "(" & sDataNoteHeader.SIGN_NAME & ")"
   End If
   sDataNoteHeader.SIGN_POS = SASDGetValue(gSaSc, rcode, "ANN_SIGN_POS")
   sDataNoteHeader.ANN_REMARK = SASDGetValue(gSaSc, rcode, "ANN_REMARK")

   sData = ""
   sData = gSaSc.SASDGetValue(rcode, ROW_COUNT)
   Rowcount = val(sData)
   ReDim mDohNos(0 To Rowcount - 1)
   Set pAnnErnAmt = New Dictionary
   For i = 0 To Rowcount - 1
      mDohNos(i) = SASDGetValue_Array(gSaSc, rcode, "DOH_NO", i)
      pAnnErnAmt.Add SASDGetValue_Array(gSaSc, rcode, "DOH_NO", i), SASDGetValue_Array(gSaSc, rcode, "ANN_ERN_AMT", i)
   Next i

   pDohNos = Join$(mDohNos, "|")

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Sub
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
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
   Call PRINT_Tab_Control_TABDEAL
   Call PRINT_Tab_Control_TABDETAIL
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
   If Not mLock Is Nothing Then Set mLock = Nothing
   If Not mCArray Is Nothing Then Set mCArray = Nothing
   If Not mCGridEx Is Nothing Then Set mCGridEx = Nothing
   If Not frmEMSS852 Is Nothing Then Set frmEMSS852 = Nothing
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
   cboCommittee_min1.Clone = gCboOfficer
   cboCommittee_min2.Clone = gCboOfficer
   cboCommittee_min3.Clone = gCboOfficer
   cboCommittee_Sale1.Clone = gCboOfficer
   cboCommittee_Sale2.Clone = gCboOfficer
   cboCommittee_Sale3.Clone = gCboOfficer
   cboDocName1.Clone = gCboOfficer
   cboSignName.Clone = gCboOfficer
   cboCommittee_min1.LockLevel = cbsOffice
   cboCommittee_min2.LockLevel = cbsOffice
   cboCommittee_min3.LockLevel = cbsOffice
   cboCommittee_Sale1.LockLevel = cbsOffice
   cboCommittee_Sale2.LockLevel = cbsOffice
   cboCommittee_Sale3.LockLevel = cbsOffice
   cboDocName1.LockLevel = cbsOffice
   cboSignName.LockLevel = cbsOffice
   Call setTab

   stbDeal.Selected(0) = True
   stbDeal.Visible = False
   stbDetail.Selected(0) = True
   stbDetail.Visible = True
   If Not modCombo.LoadDataCboProvince(cboConPrv, mConPrv(), True) Then GoTo BEFORE_EXIT

   frmGrid.Visible = True
   frmGov.Visible = False
   frmComitte.Visible = False

   frmGrid.BackColor = COLOR_TAB_PANEL
   frmGov.BackColor = COLOR_TAB_PANEL
   frmComitte.BackColor = COLOR_TAB_PANEL
   frmDoc.BackColor = COLOR_TAB_PANEL
   Frame2.BackColor = COLOR_TAB_PANEL
   Frame3.BackColor = COLOR_TAB_PANEL
   Frame5.BackColor = COLOR_TAB_PANEL
   Frame6.BackColor = COLOR_TAB_PANEL
   chkCancelDetail.BackColor = COLOR_TAB_PANEL
   mCanCANCEL = "True"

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
   cmdPrintMin.tag = gE8_CMD_PRINT & "-EMSF852"
   cmdPrint.tag = gE8_CMD_PRINT & "-EMSF853"
   cmdPrintPayout.tag = gE8_CMD_PRINT & "-EMSF804"
   cmdSaveDetail.tag = gE8_CMD_PRINT & "-EMSF806"
   
   cmdCloseDoc.tag = "CLOSE"
   cmdCancelCloseDoc.tag = "CANCEL_CLOSE"
'   Call SetTagPermission(Me, mOBJECT_CODE, True)
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ControlPermission")
   Err.Raise gErrhandler.LastErrNo, "ControlPermission", gErrhandler.LastErrMsg
End Function

Private Sub SETUI()
On Error GoTo ErrHandle
'   fraMain.Top = MAIN_TOP: fraMain.Width = MAIN_WIDTH
'   fraMain.Height = MAIN_HEIGHT: fraMain.Left = MAIN_LEFT

'   ShapeBackGround.Top = SHAPE_TOP: ShapeBackGround.Width = SHAPE_WIDTH
'   ShapeBackGround.Height = SHAPE_HEIGHT: ShapeBackGround.Left = SHAPE_LEFT

    frmGrid.BorderStyle = 0: fra_User.BorderStyle = 0

'   frmGrid.Top = FRA_CONTROL_TOP: frmGrid.Width = FRA_CONTROL_WIDTH
'   frmGrid.Height = FRA_CONTROL_HEIGHT: frmGrid.Left = FRA_CONTROL_LEFT
'
'   fraButtom.Top = FBUTTOM_TOP: fraButtom.Height = FBUTTOM_HEIGHT
'   fraButtom.Width = FBUTTOM_WIDTH: fraButtom.Left = FBUTTOM_LEFT
   Call clear_optBidType
   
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
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อเครื่องจักรกล", 4, jgexAlignLeft)
   If gCurrBudgetEquipType = gBudgetEquipType.Gov_Code Then 'นอกเงินทุน
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาประเมินตามสภาพที่เป็นจริง ที่ได้รับอนุมัติ", 4, jgexAlignRight)
   Else
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาประเมินตามสภาพที่เป็นจริง ที่ได้รับอนุมัติ", 0, jgexAlignCenter, , , False)
   End If
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then  'ในเงินทุน
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาประเมินตามสภาพที่เป็นจริง ที่ได้รับอนุมัติ", 4, jgexAlignRight)
   Else
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาประเมินตามสภาพที่เป็นจริง ที่ได้รับอนุมัติ", 0, jgexAlignCenter, , , False)
   End If
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาประเมินขั้นต่ำ", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินหลักประกัน", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาขาย", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "DISPOSAL_D_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "DISPOSAL_ID", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "APPROVE_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "DOH_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "JN2_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เหตุผลที่ยกเลิก", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "CANCEL_ANN_FLAG", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "DISPOSAL_METHOD_ID", 0, jgexAlignCenter, , , False)

   m_TotalWidth = 23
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
   Dim sBlank As String
   sBlank = ""
   Select Case enScrMode
      Case Enum_ScrMode.Initial
         cmdAdd.Visible = True: cmdAdd.enabled = cBoolTag(cmdAdd.tag)    'True
         cmdEdit.Visible = False: cmdEdit.enabled = False
         cmdDelete.Visible = False: cmdDelete.enabled = False
         cmdSearch.Visible = True: cmdSearch.enabled = cBoolTag(cmdSearch.tag)    ' True
         cmdCloseDoc.Visible = False: cmdCloseDoc.enabled = False
         cmdCancelCloseDoc.Visible = False: cmdCancelCloseDoc.enabled = False
         cmdSave.Visible = False: cmdSave.enabled = False
         cmdCancel.Visible = False: cmdCancel.enabled = False
         cmdExit.Visible = True: cmdExit.enabled = True
         cmdPrint.Visible = False: cmdPrint.enabled = False
         cmdPrintMin.Visible = False: cmdPrintMin.enabled = False
         For Each UI In Controls
            If TypeOf UI Is SmartTextBox Then
               If UI.name = txtDoc_No.name Then
                  UI.Locked = False
                  UI.TabStop = True
               Else
                  UI.Locked = True
                  UI.TabStop = False
                  UI.Text = ""
                  UI.tag = ""
               End If
               If UI.name = txtCANCEL_ANN_REASONALL.name Or UI.name = txtCANCEL_ANN_REASON.name Then
                  UI.Locked = True
                  UI.Text = ""
               End If
            ElseIf TypeOf UI Is OptionButton Then
               UI.enabled = False
            ElseIf TypeOf UI Is MaskEdBox Then
               UI.enabled = False
               If UI.name = "MskDate" Then
                  UI.Text = gConstMskDate
               End If
               If UI.name = "mskAuctionTime" Then
                  UI.Text = "__:__"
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
            'PENG 26/11/2553 CBOSELECT COMMITTEE
            ElseIf TypeOf UI Is ComboSelect Then
                     UI.enabled = False
                     UI.Text = sBlank
            ElseIf TypeOf UI Is CheckBox Then
                     UI.enabled = False
                     UI.value = 0
                     UI.tag = ""
            End If
         Next
         Call clear_optBidType
         Call enabled_optBidType(False)
         Call clear_optAnnType
         Call enabled_optAnnType(False)
         lblDocStatus.Caption = "สถานะ - "
         
      Case Enum_ScrMode.Add
         cmdAdd.Visible = True: cmdAdd.enabled = False
         cmdEdit.Visible = False: cmdEdit.enabled = False
         cmdDelete.Visible = False: cmdDelete.enabled = False
         cmdSearch.Visible = False: cmdSearch.enabled = False
         cmdCloseDoc.Visible = False: cmdCloseDoc.enabled = False
         cmdCancelCloseDoc.Visible = False: cmdCancelCloseDoc.enabled = False
         cmdSave.Visible = True: cmdSave.enabled = True
         cmdCancel.Visible = True: cmdCancel.enabled = True
         cmdExit.Visible = False: cmdExit.enabled = False
         cmdPrint.Visible = False: cmdPrint.enabled = False
         cmdPrintMin.Visible = False: cmdPrintMin.enabled = False
         For Each UI In Controls
            If TypeOf UI Is SmartTextBox Then
'                  UI.Text = ""
               If UI.name <> txtCreate_User.name And UI.name <> txtCreate_DateTime.name And _
                  UI.name <> txtUpdate_User.name And UI.name <> txtUpdate_DateTime.name And _
                  UI.name <> txtTime_Year.name And UI.name <> txtDoh_No.name And UI.name <> txtDoh_Name.name And _
                  UI.name <> txtPrice_Sale.name And UI.name <> txtTotPriceSale.name And UI.name <> txtEstimate_Value.name And _
                  UI.name <> txtgridRemark.name And UI.name <> txtPrice_Min.name And UI.name <> txtPriceInsurance.name And _
                  UI.name <> txtDetailRemark.name Then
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
               If UI.name = txtCANCEL_ANN_REASONALL.name Then
                  UI.enabled = False
                  UI.Locked = True
                  UI.Text = ""
               ElseIf UI.name = txtCANCEL_ANN_REASON.name Then
                 UI.Locked = True
                  UI.Text = ""
               End If
            ElseIf TypeOf UI Is OptionButton Then
               UI.enabled = True
            ElseIf TypeOf UI Is MaskEdBox Then
               UI.enabled = True
               If UI.name = "MskDate" Then
                  UI.enabled = True
                  UI.Text = gConstMskDate
               End If
               If UI.name = "mskAuctionTime" Then
                  UI.Text = "__:__"
               End If
            ElseIf TypeOf UI Is CommandButton Then
               If UI.name = cmdSave.name Or UI.name = cmdCancel.name Or UI.name = "cmdDate" Or UI.name = cmdAddDetail.name Then
                  UI.enabled = True
               ElseIf UI.name = "cmdFind" Then
                  UI.enabled = False
               Else
                  UI.enabled = False
               End If
            'PENG 26/11/2553 CBOSELECT COMMITTEE
            ElseIf TypeOf UI Is ComboSelect Then
                     UI.enabled = True
                     UI.Text = sBlank
            ElseIf TypeOf UI Is CheckBox Then
                     UI.enabled = False
                     UI.value = 0
                     UI.tag = ""
            End If
         Next
         
         Call clear_optBidType
         Call enabled_optBidType(True)
         Call clear_optAnnType
         Call enabled_optAnnType(True)
         lblDocStatus.Caption = "สถานะ - "

      Case Enum_ScrMode.Edit
         cmdAdd.Visible = False: cmdAdd.enabled = False
         cmdEdit.Visible = True: cmdEdit.enabled = False
         cmdDelete.Visible = False: cmdDelete.enabled = False
         cmdSearch.Visible = False: cmdSearch.enabled = False
         cmdCloseDoc.Visible = False: cmdCloseDoc.enabled = False
         cmdCancelCloseDoc.Visible = False: cmdCancelCloseDoc.enabled = False
         cmdSave.Visible = True: cmdSave.enabled = True
         cmdCancel.Visible = True: cmdCancel.enabled = True
         cmdExit.Visible = False: cmdExit.enabled = False
         cmdPrint.Visible = False: cmdPrint.enabled = False
         cmdPrintMin.Visible = False: cmdPrintMin.enabled = False
         For Each UI In Controls
            If TypeOf UI Is SmartTextBox Then
               If UI.name <> txtCreate_User.name And UI.name <> txtCreate_DateTime.name And _
                  UI.name <> txtUpdate_User.name And UI.name <> txtUpdate_DateTime.name And _
                  UI.name <> txtTime_Year.name And UI.name <> txtDoh_No.name And UI.name <> txtDoh_Name.name And _
                  UI.name <> txtPrice_Sale.name And UI.name <> txtTotPriceSale.name And UI.name <> txtYear.name And UI.name <> txtYear.name Then
                     UI.Locked = False
                     UI.TabStop = True
               Else
                  UI.Locked = True
                  UI.TabStop = False

               End If
               If UI.name = txtCANCEL_ANN_REASONALL.name Or UI.name = txtCANCEL_ANN_REASON.name Then
                  UI.Locked = False
               End If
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
            'PENG 26/11/2553 CBOSELECT COMMITTEE
            ElseIf TypeOf UI Is ComboSelect Then
                     UI.enabled = True
            ElseIf TypeOf UI Is CheckBox Then
                     UI.enabled = True
            End If
         Next
         Call enabled_optBidType(True)
         Call enabled_optAnnType(True)
         
         ' Force Locked / Disabled Control
         If mRcpBailCnt > 0 Then
            txtYear.Locked = True
            txtDoc_No.Locked = True
            MskDate(0).enabled = False
            cmdDate(0).enabled = False
            Call enabled_optBidType(False)
            Call enabled_optAnnType(False)
            txtAnnErnAmt.Locked = True
            MskDate(1).enabled = False
            cmdDate(1).enabled = False
         End If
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
   
   Call FillData
   Call ControlEditDetail
   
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
   Call ControlEditDetail
   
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

Private Sub optAnnType_Click(Index As Integer)
   If Index = 0 Then
      Label15.Visible = False
      txtPriceInsurance.Visible = False
      
      '' Clear Price Insurance in grid
      Dim i As Integer
      For i = 1 To mCArray.ItemCount
         mCArray(i, CONST_PRICE_INSURANCE) = ""
      Next i
      mCGridEx.Rebind
   Else
      Label15.Visible = True
      txtPriceInsurance.Visible = True
   End If
End Sub

Private Sub optBidType_Click(Index As Integer)
   If Index = 1 Then
      stbDetail.Selected(0) = True
      stbDetail.Visible = False
      stbDeal.Selected(0) = True
      stbDeal.Visible = True
      lblStampDate.Caption = "วันที่บันทึกข้อความ"
      lblDocNo.Caption = "เลขที่บันทึกข้อความ"
   Else
      stbDetail.Selected(0) = True
      stbDetail.Visible = True
      stbDeal.Selected(0) = True
      stbDeal.Visible = False
      lblStampDate.Caption = "วันที่ปิดประกาศ "
      lblDocNo.Caption = "เลขที่ประกาศ "
   End If
      Me.frmGrid.Visible = True
      Me.frmComitte.Visible = False
      Me.frmDoc.Visible = False
      Call ReplaceData
End Sub

Private Sub stbDeal_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Select Case Index
      Case 0
         Me.frmGrid.Visible = False
         Me.frmComitte.Visible = False
         Me.frmGov.Visible = False
         Me.frmDoc.Visible = False
         Me.frmGrid.Visible = True
      Case 1
         Me.frmGrid.Visible = False
         Me.frmComitte.Visible = False
         Me.frmGov.Visible = False
         Me.frmDoc.Visible = False
         Me.frmComitte.Visible = True
      Case 2
         Me.frmGrid.Visible = False
         Me.frmComitte.Visible = False
         Me.frmGov.Visible = False
         Me.frmDoc.Visible = False
         Me.frmGov.Visible = True
         Me.MskAddress.Text = gUser.Org_Code & "-" & gUser.Org_SubCode
         Me.txtDescAdderss.Text = gUser.Org_Name
         Me.txtTel.Text = gUser.Parent_Org_Tel
         Me.MskAddress.enabled = False
   End Select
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

Private Sub stbDetail_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Select Case Index
      Case 0
         Me.frmGrid.Visible = False
         Me.frmComitte.Visible = False
         Me.frmGov.Visible = False
         Me.frmDoc.Visible = False
         Me.frmGrid.Visible = True
      Case 1
         Me.frmGrid.Visible = False
         Me.frmComitte.Visible = False
         Me.frmGov.Visible = False
         Me.frmDoc.Visible = False
         Me.frmComitte.Visible = True
      Case 2
         Me.frmGrid.Visible = False
         Me.frmComitte.Visible = False
         Me.frmGov.Visible = False
         Me.frmDoc.Visible = False
         Me.frmDoc.Visible = True
   End Select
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

'Private Sub cboCommittee_min1_GotFocus()
'On Error GoTo ErrHandle
'Call SetHighLightTextBox(cboCommittee_min1)
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "cboCommittee_min1_GotFocus")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub
'Private Sub cboCommittee_min2_GotFocus()
'On Error GoTo ErrHandle
'Call SetHighLightTextBox(cboCommittee_min2)
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "cboCommittee_min2_GotFocus")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub
'Private Sub cboCommittee_min3_GotFocus()
'On Error GoTo ErrHandle
'Call SetHighLightTextBox(cboCommittee_min3)
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "cboCommittee_min3_GotFocus")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub
'Private Sub txtCommittee_Sale1_GotFocus()
'On Error GoTo ErrHandle
'Call SetHighLightTextBox(txtCommittee_Sale1)
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "txtCommittee_Sale1_GotFocus")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub

'Private Sub txtCommittee_Sale2_GotFocus()
'On Error GoTo ErrHandle
'Call SetHighLightTextBox(txtCommittee_Sale2)
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "txtCommittee_Sale2_GotFocus")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub

'Private Sub txtCommittee_Sale3_GotFocus()
'On Error GoTo ErrHandle
'Call SetHighLightTextBox(txtCommittee_Sale3)
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "txtCommittee_Sale3_GotFocus")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub

Private Sub txtDoc_No_Change()
On Error GoTo ErrHandle
   If mScreenMasterMode.Mode = Initial Then
       Call bSetUI(mScreenMasterMode.Mode)
       Call mCArray.Clear
       Call mCGridEx.Rebind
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

Private Sub txtDoc_No_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim blnNotEditData As Boolean
   Dim sCode As String
   Dim ErrCode As Long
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
            If Not LoadData(ErrCode, "E", sCode, blnNotEditData) Then GoTo BEFORE_EXIT
               Call Chk_Enable_Master(ErrCode)
               If ErrCode <> RET_DATA_NOT_FOUND Then
                  Call Check_DocStatus(Trim$(txtYear.tag))
               End If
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

Private Sub txtPrice_Min_GotFocus()
On Error GoTo ErrHandle
   Call SetReplaceFormatNumberTextBox(txtPrice_Min, 2, False)
   Call SetHighLightTextBox(txtPrice_Min)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPrice_Min_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPrice_Min_LostFocus()
On Error GoTo ErrHandle
   Call SetReplaceFormatNumberTextBox(txtPrice_Min, 2, True)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPrice_Min_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function AddCommonVars(gSaSc As SASc_5, lngSin As Long) As Boolean
   On Error GoTo ErrHandle

   AddCommonVars = False




   AddCommonVars = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddCommonVars")
   Err.Raise gErrhandler.LastErrNo, "AddCommonVars", gErrhandler.LastErrMsg
End Function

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
   Dim in_BIDDER_NAME As String, in_BIDDER_CARD_ID As String
   Dim in_BIDDER_COMPANY As String, in_BIDDER_COMP_NO As String
   Dim in_REMARK As String, in_TOTAL_PRICE As String
   Dim in_COMMITTEE_MIN1 As String, in_COMMITTEE_MIN2 As String
   Dim in_COMMITTEE_MIN3 As String, in_COMMITTEE_SALES1 As String
   Dim in_COMMITTEE_SALES2 As String, in_COMMITTEE_SALES3 As String
   Dim in_RESULT_DOC_NO As String, in_RESULT_DOC_DATE As String
   Dim in_USER_NAME As String
   Dim in_APPROVE_ID As String, in_DOH_ID As String
   Dim in_JN2_ID As String, in_PRICE_MIN As String
   Dim in_PRICE_SALES As String, in_REMARK_D As String
   Dim sDetailThai As String
   Dim in_POSITION_MIN1 As String, in_POSITION_MIN2 As String
   Dim in_POSITION_MIN3 As String
   Dim in_POSITION_SALE1 As String, in_POSITION_SALE2 As String
   Dim in_POSITION_SALE3 As String
   Dim in_BID_TYPE As String
   ' KACHANBADIN ADD FIELD 30-11-2010
   Dim in_ANN_TYPE As String
   Dim in_ANN_SUBJECT As String
   Dim in_ANN_WISH As String
   Dim in_ANN_ERN_AMT As String
   Dim in_ANN_SHOW_PLACE As String
   Dim in_ANN_SHOW_PLACE_BY As String
   Dim in_ANN_AUCTION_PLACE As String
   Dim in_ANN_AUCTION_DATETIME As String
   Dim in_ANN_SIGN_NAME As String
   Dim in_ANN_SIGN_POS As String
   Dim in_ANN_REMARK As String
   Dim in_DETAIL_REMARK As String
   Dim in_NOTE_ORG_PART As String
   Dim in_NOTE_SUBJECT As String
   Dim in_NOTE_INFORM As String
   Dim in_NOTE_APPR_DESC As String
   Dim in_NOTE_APPR_DATE As String
   Dim in_NOTE_APPR_PROC_DESC As String
   Dim in_NOTE_APPR_PROC_AMT As String
   Dim in_NOTE_COST_AMT As String
   Dim in_NOTE_BIDDER_NAME As String
   Dim in_NOTE_BIDDER_NO As String
   Dim in_NOTE_BIDDER_MOO As String
   Dim in_NOTE_BIDDER_ROAD As String
   Dim in_NOTE_BIDDER_TUMBON As String
   Dim in_NOTE_BIDDER_AMPHUR As String
   Dim in_NOTE_BIDDER_PROVINCE As String
   Dim in_NOTE_BIDDER_PRICE As String
   Dim in_NOTE_SIGN_NAME As String
   Dim in_NOTE_SIGN_POS As String
   Dim in_DOC_STATUS As String

   Insert_ToDB = False

   in_Org_ID = gUser.ORG_ID
   in_BUDGET_EQUIP_TYPE = gCurrBudgetEquipType
   in_DISPOSAL_METHOD_ID = gConstDISPOSAL_METHOD_ID_1
   in_DOC_NO = Trim$(txtDoc_No.Text)
   If MskDate(0).Text <> gConstMskDate Then
      If Validate_Date(MskDate(0).Text, False, , "วันที่ประกาศ", , False) Then
         in_DOC_DATE = DateDMY2YMD(MskDate(0).Text)
      Else
         GoTo BEFORE_EXIT
      End If
   End If
   in_BUDGET_YEAR = Trim$(txtYear.Text)
   in_BID_TYPE = get_optBidType()
   in_ANN_TYPE = get_optAnnType()

   'รายชื่อคณะกรรมการ
   in_COMMITTEE_MIN1 = Trim$(cboCommittee_min1.Text)
   in_COMMITTEE_MIN2 = Trim$(cboCommittee_min2.Text)
   in_COMMITTEE_MIN3 = Trim$(cboCommittee_min3.Text)
   in_COMMITTEE_SALES1 = Trim$(cboCommittee_Sale1.Text)
   in_COMMITTEE_SALES2 = Trim$(cboCommittee_Sale2.Text)
   in_COMMITTEE_SALES3 = Trim$(cboCommittee_Sale3.Text)
   in_POSITION_MIN1 = Trim$(txtPosition_1.Text)
   in_POSITION_MIN2 = Trim$(txtPosition_2.Text)
   in_POSITION_MIN3 = Trim$(txtPosition_3.Text)
   in_POSITION_SALE1 = Trim$(txtPositionSale1.Text)
   in_POSITION_SALE2 = Trim$(txtPositionSale2.Text)
   in_POSITION_SALE3 = Trim$(txtPositionSale3.Text)

   'รายละเอียดประกาศขายทอดตลาด
   in_ANN_SUBJECT = Trim$(txtAnnSubject.Text)
   in_ANN_WISH = Trim$(txtAnnWish.Text)
   in_ANN_ERN_AMT = Format_Number(Trim$(txtAnnErnAmt.Text), 2, False)
   in_ANN_SHOW_PLACE = Trim$(txtAnnShowPlace.Text)
   in_ANN_SHOW_PLACE_BY = Trim$(txtAnnShowPlaceby.Text)
   in_ANN_AUCTION_PLACE = Trim$(txtAnnAuctionPlace.Text)
   If MskDate(1).Text <> gConstMskDate Then
      If Validate_Date(MskDate(1).Text, True, , "ประมูลในวันที่", True, False) Then
         in_ANN_AUCTION_DATETIME = DateDMY2YMD(MskDate(1).Text) & " " & Replace(mskAuctionTime.Text, "_", "0") & ":00"
      Else
         GoTo BEFORE_EXIT
      End If
   End If
   in_ANN_SIGN_NAME = Trim$(cboDocName1.Text)
   in_ANN_SIGN_POS = Trim$(txtPostionDonName1.Text)
   in_ANN_REMARK = Trim$(txtAnnRemark.Text)

   'บันทึกข้อความตกลงราคา
   in_NOTE_ORG_PART = Trim$(txtSubGov.Text)
   in_NOTE_SUBJECT = Trim$(txtSubject.Text)
   in_NOTE_INFORM = Trim$(txtInform.Text)
   in_NOTE_APPR_DESC = Trim$(txtFollowApporve.Text)
   If MskDate(4).Text <> gConstMskDate Then
      If Validate_Date_MaskEd(MskDate(4), "ลงวันที่", True) Then
         in_NOTE_APPR_DATE = DateDMY2YMD(MskDate(4).Text)
      Else
         GoTo BEFORE_EXIT
      End If
   End If
   in_NOTE_APPR_PROC_DESC = Trim$(txtApprove.Text)
   in_NOTE_APPR_PROC_AMT = Format_Number(Trim$(txtAppAmountDetail.Text), 0, False)
   in_NOTE_COST_AMT = Format_Number(Trim$(txtComEstimateAmt.Text), 2, False)
   in_NOTE_BIDDER_NAME = Trim$(txtResualt.Text)
   in_NOTE_BIDDER_NO = Trim$(txtAddNo.Text)
   in_NOTE_BIDDER_MOO = Trim$(txtMoo.Text)
   in_NOTE_BIDDER_ROAD = Trim$(txtRoad.Text)
   in_NOTE_BIDDER_TUMBON = Trim$(txtTumbon.Text)
   in_NOTE_BIDDER_AMPHUR = Trim$(txtDistinct.Text)
   in_NOTE_BIDDER_PROVINCE = Trim$(cboConPrv.Text)
   in_NOTE_BIDDER_PRICE = Format_Number(Trim$(txtSendPrice.Text), 2, False)
   in_NOTE_SIGN_NAME = Trim$(cboSignName.Text)
   in_NOTE_SIGN_POS = Trim$(txtSignPos.Text)

   in_DETAIL_REMARK = Trim$(txtDetailRemark.Text)
   in_DOC_STATUS = DOC_STATUS_NOTICE

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_ID", in_Org_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", in_BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "DISPOSAL_METHOD_ID", in_DISPOSAL_METHOD_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "DOC_NO", in_DOC_NO) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "DOC_DATE", in_DOC_DATE) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", in_BUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "COMMITTEE_MIN1", in_COMMITTEE_MIN1) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "COMMITTEE_MIN2", in_COMMITTEE_MIN2) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "COMMITTEE_MIN3", in_COMMITTEE_MIN3) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "COMMITTEE_SALES1", in_COMMITTEE_SALES1) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "COMMITTEE_SALES2", in_COMMITTEE_SALES2) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "COMMITTEE_SALES3", in_COMMITTEE_SALES3) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "POSITION_MIN1", in_POSITION_MIN1) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "POSITION_MIN2", in_POSITION_MIN2) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "POSITION_MIN3", in_POSITION_MIN3) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "POSITION_SALES1", in_POSITION_SALE1) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "POSITION_SALES2", in_POSITION_SALE2) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "POSITION_SALES3", in_POSITION_SALE3) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "BID_TYPE", in_BID_TYPE) Then GoTo BEFORE_EXIT

   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ANN_TYPE", in_ANN_TYPE) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ANN_SUBJECT", in_ANN_SUBJECT) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ANN_WISH", in_ANN_WISH) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ANN_ERN_AMT", in_ANN_ERN_AMT) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ANN_SHOW_PLACE", in_ANN_SHOW_PLACE) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ANN_SHOW_PLACE_BY", in_ANN_SHOW_PLACE_BY) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ANN_AUCTION_PLACE", in_ANN_AUCTION_PLACE) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ANN_AUCTION_DATETIME", in_ANN_AUCTION_DATETIME) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ANN_SIGN_NAME", in_ANN_SIGN_NAME) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ANN_SIGN_POS", in_ANN_SIGN_POS) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ANN_REMARK", in_ANN_REMARK) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "DETAIL_REMARK", in_DETAIL_REMARK) Then GoTo BEFORE_EXIT

   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_ORG_PART", in_NOTE_ORG_PART) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_SUBJECT", in_NOTE_SUBJECT) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_INFORM", in_NOTE_INFORM) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_APPR_DESC", in_NOTE_APPR_DESC) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_APPR_DATE", in_NOTE_APPR_DATE) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_APPR_PROC_DESC", in_NOTE_APPR_PROC_DESC) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_APPR_PROC_AMT", in_NOTE_APPR_PROC_AMT) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_COST_AMT", in_NOTE_COST_AMT) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_BIDDER_NAME", in_NOTE_BIDDER_NAME) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_BIDDER_NO", in_NOTE_BIDDER_NO) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_BIDDER_MOO", in_NOTE_BIDDER_MOO) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_BIDDER_ROAD", in_NOTE_BIDDER_ROAD) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_BIDDER_TUMBON", in_NOTE_BIDDER_TUMBON) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_BIDDER_AMPHUR", in_NOTE_BIDDER_AMPHUR) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_BIDDER_PROVINCE", in_NOTE_BIDDER_PROVINCE) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_BIDDER_PRICE", in_NOTE_BIDDER_PRICE) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_SIGN_NAME", in_NOTE_SIGN_NAME) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_SIGN_POS", in_NOTE_SIGN_POS) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "DOC_STATUS", in_DOC_STATUS) Then GoTo BEFORE_EXIT
   'ROW_COUNT
   lngRowCount = 0
   For i = 1 To mCArray.ItemCount
      in_APPROVE_ID = Trim$(mCArray.data(i, CONST_APPROVE_ID))
      in_DOH_ID = Trim$(mCArray.data(i, CONST_DOH_ID))
      in_JN2_ID = Trim$(mCArray.data(i, CONST_JN2_ID))
      in_PRICE_MIN = Format_Number(Trim$(mCArray.data(i, CONST_PRICE_MIN)), 2, False)
      in_PRICE_SALES = Trim$(mCArray.data(i, CONST_PRICE_SALES))
      in_REMARK = Trim$(mCArray.data(i, CONST_REMARK))
      If in_ANN_TYPE = "A" Then
         in_ANN_ERN_AMT = "0"
      Else
         in_ANN_ERN_AMT = UnFormat_Number(mCArray.data(i, CONST_PRICE_INSURANCE))
      End If

      If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "APPROVE_ID", in_APPROVE_ID, lngRowCount) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "DOH_ID", in_DOH_ID, lngRowCount) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "JN2_ID", in_JN2_ID, lngRowCount) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "PRICE_MIN", in_PRICE_MIN, lngRowCount) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "ANN_ERN_AMT", in_ANN_ERN_AMT, lngRowCount) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "PRICE_SALES", in_PRICE_SALES, lngRowCount) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "REMARK", in_REMARK, lngRowCount) Then GoTo BEFORE_EXIT
      lngRowCount = lngRowCount + 1
   Next
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ROW_COUNT", CStr(lngRowCount)) Then GoTo BEFORE_EXIT
   mServiceName = "E8_InsEQBefDisposal"
   If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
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

Private Function Close_ToDB(Optional isCancel As Boolean = False) As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim sData As String, sDetailThai As String
   Dim in_DISPOSAL_ID As String
   Dim in_SERVICE_OPTION As String
   Dim mServiceName As String
   Close_ToDB = False

   in_DISPOSAL_ID = Trim$(txtDoc_No.tag)
   in_SERVICE_OPTION = IIf(isCancel, "C", "A")
   mServiceName = "E8_CloseEQBefDisposal"

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "DISPOSAL_ID", in_DISPOSAL_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", in_SERVICE_OPTION) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If rcode <= 0 Then
      Call GetResMsg(0, GetMsg(edit_Data_Fail), mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
      Call EndProgram
      GoTo BEFORE_EXIT
   End If
   sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
   If val(sData) = RET_DUPLICATE_DATA Or val(sData) = RET_INVALID_PRECONDITION Then
      sData = gSaSc.SASDGetValue(rcode, RET_MSG)
      sDetailThai = gSaSc.SASDGetValue(rcode, RET_MSG_TH)
      Call GetResMsg(0, GetMsg(edit_Data_Fail, vbNewLine & sDetailThai), sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   ElseIf val(sData) = RET_ERROR_CUSTOM Then
      sDetailThai = gSaSc.SASDGetValue(rcode, RET_MSG_TH)
      sData = gSaSc.SASDGetValue(rcode, RET_MSG)
      Call MsgBox(sDetailThai, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
      Call GetResMsg(0, GetMsg(edit_Data_Fail), sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If

   Close_ToDB = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Close_ToDB")
   Err.Raise gErrhandler.LastErrNo, "Close_ToDB", gErrhandler.LastErrMsg
End Function

Private Function Delete_ToDB() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim sData As String, sDetailThai As String
   Dim in_DISPOSAL_ID As String
   Dim mServiceName As String
   Delete_ToDB = False
   in_DISPOSAL_ID = Trim$(txtDoc_No.tag)
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "DISPOSAL_ID", in_DISPOSAL_ID) Then GoTo BEFORE_EXIT
   mServiceName = "E8_DelEQBefDisposal"
   If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If rcode <= 0 Then
      Call GetResMsg(0, GetMsg(Delete_Data_Fail), mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
      Call EndProgram
      GoTo BEFORE_EXIT
   End If
   sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
   If val(sData) = RET_DUPLICATE_DATA Or val(sData) = RET_INVALID_PRECONDITION Then
      sData = gSaSc.SASDGetValue(rcode, RET_MSG)
      sDetailThai = gSaSc.SASDGetValue(rcode, RET_MSG_TH)
      Call GetResMsg(0, GetMsg(Delete_Data_Fail, vbNewLine & sDetailThai), sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   ElseIf val(sData) = RET_ERROR_CUSTOM Then
      sDetailThai = gSaSc.SASDGetValue(rcode, RET_MSG_TH)
      sData = gSaSc.SASDGetValue(rcode, RET_MSG)
      Call MsgBox(sDetailThai, vbCritical, MSG_TITLE_CRITICAL)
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
   Dim sData As String, sDetailThai As String
   Dim in_DISPOSAL_ID As String, in_BUDGET_EQUIP_TYPE As String
   Dim in_DISPOSAL_METHOD_ID As String, in_DOC_NO As String
   Dim in_DOC_DATE As String, in_BUDGET_YEAR As String
   Dim in_BIDDER_NAME As String, in_BIDDER_CARD_ID As String
   Dim in_BIDDER_COMPANY As String, in_BIDDER_COMP_NO As String
   Dim in_REMARK As String, in_TOTAL_PRICE As String
   Dim in_COMMITTEE_MIN1 As String, in_COMMITTEE_MIN2 As String
   Dim in_COMMITTEE_MIN3 As String, in_COMMITTEE_SALES1 As String
   Dim in_COMMITTEE_SALES2 As String, in_COMMITTEE_SALES3 As String
   Dim in_RESULT_DOC_NO As String, in_RESULT_DOC_DATE As String
   Dim in_USER_NAME As String
   Dim in_APPROVE_ID As String, in_DOH_ID As String
   Dim in_JN2_ID As String, in_PRICE_MIN As String
   Dim in_PRICE_SALES As String, in_REMARK_D As String
   Dim i As Long, lngRowCount As Long
   Dim mServiceName As String
   Dim in_POSITION_MIN1 As String, in_POSITION_MIN2 As String
   Dim in_POSITION_MIN3 As String
   Dim in_POSITION_SALE1 As String, in_POSITION_SALE2 As String
   Dim in_POSITION_SALE3 As String
   Dim in_BID_TYPE As String
   Dim in_ANN_TYPE As String
   Dim in_ANN_SUBJECT As String
   Dim in_ANN_WISH As String
   Dim in_ANN_ERN_AMT As String
   Dim in_ANN_SHOW_PLACE As String
   Dim in_ANN_SHOW_PLACE_BY As String
   Dim in_ANN_AUCTION_PLACE As String
   Dim in_ANN_AUCTION_DATETIME As String
   Dim in_ANN_SIGN_NAME As String
   Dim in_ANN_SIGN_POS As String
   Dim in_ANN_REMARK As String
   Dim in_DETAIL_REMARK As String
   Dim in_NOTE_ORG_PART As String
   Dim in_NOTE_SUBJECT As String
   Dim in_NOTE_INFORM As String
   Dim in_NOTE_APPR_DESC As String
   Dim in_NOTE_APPR_DATE As String
   Dim in_NOTE_APPR_PROC_DESC As String
   Dim in_NOTE_APPR_PROC_AMT As String
   Dim in_NOTE_COST_AMT As String
   Dim in_NOTE_BIDDER_NAME As String
   Dim in_NOTE_BIDDER_NO As String
   Dim in_NOTE_BIDDER_MOO As String
   Dim in_NOTE_BIDDER_ROAD As String
   Dim in_NOTE_BIDDER_TUMBON As String
   Dim in_NOTE_BIDDER_AMPHUR As String
   Dim in_NOTE_BIDDER_PROVINCE As String
   Dim in_NOTE_BIDDER_PRICE As String
   Dim in_NOTE_SIGN_NAME As String
   Dim in_NOTE_SIGN_POS As String
   Dim in_CANCEL_ANN_REASON As String
   Dim in_DOC_STATUS As String
   Dim in_CANCEL_ANN_FLAG As String
   Dim in_DISPOSAL_D_ID As String
   Update_ToDB = False
   in_DISPOSAL_ID = Trim$(txtDoc_No.tag)
   in_DISPOSAL_METHOD_ID = gConstDISPOSAL_METHOD_ID_1
   in_DOC_NO = txtDoc_No.Text
   If MskDate(0).Text <> gConstMskDate Then
      If Validate_Date(MskDate(0).Text, False, , "วันที่ประกาศ", , False) Then
         in_DOC_DATE = DateDMY2YMD(MskDate(0).Text)
      Else
         GoTo BEFORE_EXIT
      End If
   End If
   in_BUDGET_YEAR = Trim$(txtYear.Text)
   in_BID_TYPE = get_optBidType()
   in_ANN_TYPE = get_optAnnType()

   'รายชื่อคณะกรรมการ
   in_COMMITTEE_MIN1 = Trim$(cboCommittee_min1.Text)
   in_COMMITTEE_MIN2 = Trim$(cboCommittee_min2.Text)
   in_COMMITTEE_MIN3 = Trim$(cboCommittee_min3.Text)
   in_POSITION_MIN1 = Trim$(txtPosition_1.Text)
   in_POSITION_MIN2 = Trim$(txtPosition_2.Text)
   in_POSITION_MIN3 = Trim$(txtPosition_3.Text)

   in_COMMITTEE_SALES1 = Trim$(cboCommittee_Sale1.Text)
   in_COMMITTEE_SALES2 = Trim$(cboCommittee_Sale2.Text)
   in_COMMITTEE_SALES3 = Trim$(cboCommittee_Sale3.Text)
   in_POSITION_SALE1 = Trim$(txtPositionSale1.Text)
   in_POSITION_SALE2 = Trim$(txtPositionSale2.Text)
   in_POSITION_SALE3 = Trim$(txtPositionSale3.Text)

   'รายละเอียดประกาศขายทอดตลาด
   in_ANN_SUBJECT = Trim$(txtAnnSubject.Text)
   in_ANN_WISH = Trim$(txtAnnWish.Text)
   in_ANN_ERN_AMT = Format_Number(Trim$(txtAnnErnAmt.Text), 2, False)
   in_ANN_SHOW_PLACE = Trim$(txtAnnShowPlace.Text)
   in_ANN_SHOW_PLACE_BY = Trim$(txtAnnShowPlaceby.Text)
   in_ANN_AUCTION_PLACE = Trim$(txtAnnAuctionPlace.Text)
   If MskDate(1).Text <> gConstMskDate Then
      'If Validate_Date_MaskEd(MskDate(1), "ประมูลในวันที่", True) Then
      If Validate_Date(MskDate(1).Text, True, , "ประมูลในวันที่", True, False) Then
        in_ANN_AUCTION_DATETIME = DateDMY2YMD(MskDate(1).Text) & " " & Replace(mskAuctionTime.Text, "_", "0") & ":00"
      Else
         GoTo BEFORE_EXIT
      End If
   End If
   in_ANN_SIGN_NAME = Trim$(cboDocName1.Text)
   in_ANN_SIGN_POS = Trim$(txtPostionDonName1.Text)
   in_ANN_REMARK = Trim$(txtAnnRemark.Text)

   'บันทึกข้อความตกลงราคา
   in_NOTE_ORG_PART = Trim$(txtSubGov.Text)
   in_NOTE_SUBJECT = Trim$(txtSubject.Text)
   in_NOTE_INFORM = Trim$(txtInform.Text)
   in_NOTE_APPR_DESC = Trim$(txtFollowApporve.Text)
   If MskDate(4).Text <> gConstMskDate Then
      If Validate_Date_MaskEd(MskDate(4), "ลงวันที่", True) Then
         in_NOTE_APPR_DATE = DateDMY2YMD(MskDate(4).Text)
      Else
         GoTo BEFORE_EXIT
      End If
   End If
   in_NOTE_APPR_PROC_DESC = Trim$(txtApprove.Text)
   in_NOTE_APPR_PROC_AMT = Format_Number(Trim$(txtAppAmountDetail.Text), 0, False)
   in_NOTE_COST_AMT = Format_Number(Trim$(txtComEstimateAmt.Text), 2, False)
   in_NOTE_BIDDER_NAME = Trim$(txtResualt.Text)
   in_NOTE_BIDDER_NO = Trim$(txtAddNo.Text)
   in_NOTE_BIDDER_MOO = Trim$(txtMoo.Text)
   in_NOTE_BIDDER_ROAD = Trim$(txtRoad.Text)
   in_NOTE_BIDDER_TUMBON = Trim$(txtTumbon.Text)
   in_NOTE_BIDDER_AMPHUR = Trim$(txtDistinct.Text)
   in_NOTE_BIDDER_PROVINCE = Trim$(cboConPrv.Text)
   in_NOTE_BIDDER_PRICE = Format_Number(Trim$(txtSendPrice.Text), 2, False)
   in_NOTE_SIGN_NAME = Trim$(cboSignName.Text)
   in_NOTE_SIGN_POS = Trim$(txtSignPos.Text)

   in_DETAIL_REMARK = Trim$(txtDetailRemark.Text)
   in_DOC_STATUS = get_DocStatus()
   in_CANCEL_ANN_REASON = txtCANCEL_ANN_REASONALL.Text

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "DISPOSAL_ID", in_DISPOSAL_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "DISPOSAL_METHOD_ID", in_DISPOSAL_METHOD_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "DOC_NO", in_DOC_NO) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "DOC_DATE", in_DOC_DATE) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", in_BUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "COMMITTEE_MIN1", in_COMMITTEE_MIN1) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "COMMITTEE_MIN2", in_COMMITTEE_MIN2) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "COMMITTEE_MIN3", in_COMMITTEE_MIN3) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "COMMITTEE_SALES1", in_COMMITTEE_SALES1) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "COMMITTEE_SALES2", in_COMMITTEE_SALES2) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "COMMITTEE_SALES3", in_COMMITTEE_SALES3) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "POSITION_MIN1", in_POSITION_MIN1) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "POSITION_MIN2", in_POSITION_MIN2) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "POSITION_MIN3", in_POSITION_MIN3) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "POSITION_SALES1", in_POSITION_SALE1) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "POSITION_SALES2", in_POSITION_SALE2) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "POSITION_SALES3", in_POSITION_SALE3) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "BID_TYPE", in_BID_TYPE) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ANN_TYPE", in_ANN_TYPE) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ANN_SUBJECT", in_ANN_SUBJECT) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ANN_WISH", in_ANN_WISH) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ANN_ERN_AMT", in_ANN_ERN_AMT) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ANN_SHOW_PLACE", in_ANN_SHOW_PLACE) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ANN_SHOW_PLACE_BY", in_ANN_SHOW_PLACE_BY) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ANN_AUCTION_PLACE", in_ANN_AUCTION_PLACE) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ANN_AUCTION_DATETIME", in_ANN_AUCTION_DATETIME) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ANN_SIGN_NAME", in_ANN_SIGN_NAME) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ANN_SIGN_POS", in_ANN_SIGN_POS) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ANN_REMARK", in_ANN_REMARK) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "DETAIL_REMARK", in_DETAIL_REMARK) Then GoTo BEFORE_EXIT

   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_ORG_PART", in_NOTE_ORG_PART) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_SUBJECT", in_NOTE_SUBJECT) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_INFORM", in_NOTE_INFORM) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_APPR_DESC", in_NOTE_APPR_DESC) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_APPR_DATE", in_NOTE_APPR_DATE) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_APPR_PROC_DESC", in_NOTE_APPR_PROC_DESC) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_APPR_PROC_AMT", in_NOTE_APPR_PROC_AMT) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_COST_AMT", in_NOTE_COST_AMT) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_BIDDER_NAME", in_NOTE_BIDDER_NAME) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_BIDDER_NO", in_NOTE_BIDDER_NO) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_BIDDER_MOO", in_NOTE_BIDDER_MOO) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_BIDDER_ROAD", in_NOTE_BIDDER_ROAD) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_BIDDER_TUMBON", in_NOTE_BIDDER_TUMBON) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_BIDDER_AMPHUR", in_NOTE_BIDDER_AMPHUR) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_BIDDER_PROVINCE", in_NOTE_BIDDER_PROVINCE) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_BIDDER_PRICE", in_NOTE_BIDDER_PRICE) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_SIGN_NAME", in_NOTE_SIGN_NAME) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "NOTE_SIGN_POS", in_NOTE_SIGN_POS) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "CANCEL_ANN_REASON", in_CANCEL_ANN_REASON) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "DOC_STATUS", in_DOC_STATUS) Then GoTo BEFORE_EXIT
   'ROW_COUNT
   lngRowCount = 0
   For i = 1 To mCArray.ItemCount
      in_APPROVE_ID = Trim$(mCArray.data(i, CONST_APPROVE_ID))
      in_DOH_ID = Trim$(mCArray.data(i, CONST_DOH_ID))
      in_JN2_ID = Trim$(mCArray.data(i, CONST_JN2_ID))
      in_PRICE_MIN = Format_Number(Trim$(mCArray.data(i, CONST_PRICE_MIN)), 2, False)
      in_PRICE_SALES = Format_Number(Trim$(mCArray.data(i, CONST_PRICE_SALES)), 2, False)
      in_REMARK = Trim$(mCArray.data(i, CONST_REMARK))
      in_CANCEL_ANN_REASON = Trim$(mCArray.data(i, CONST_CANCEL_ANN_REASON))
      in_CANCEL_ANN_FLAG = Trim$(mCArray.data(i, CONST_CANCEL_ANN_FLAG))
      in_DISPOSAL_D_ID = Trim$(mCArray.data(i, CONST_DISPOSAL_D_ID))
      If in_ANN_TYPE = "A" Then
         in_ANN_ERN_AMT = "0"
      Else
         in_ANN_ERN_AMT = UnFormat_Number(mCArray.data(i, CONST_PRICE_INSURANCE))
      End If

      If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "APPROVE_ID", in_APPROVE_ID, lngRowCount) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "DOH_ID", in_DOH_ID, lngRowCount) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "JN2_ID", in_JN2_ID, lngRowCount) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "PRICE_MIN", in_PRICE_MIN, lngRowCount) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "ANN_ERN_AMT", in_ANN_ERN_AMT, lngRowCount) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "PRICE_SALES", in_PRICE_SALES, lngRowCount) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "REMARK", in_REMARK, lngRowCount) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "CANCEL_ANN_FLAG", in_CANCEL_ANN_FLAG, lngRowCount) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "CANCEL_ANN_REASON", in_CANCEL_ANN_REASON, lngRowCount) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "DISPOSAL_D_ID", in_DISPOSAL_D_ID, lngRowCount) Then GoTo BEFORE_EXIT
      lngRowCount = lngRowCount + 1
   Next
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ROW_COUNT", CStr(lngRowCount)) Then GoTo BEFORE_EXIT
   mServiceName = "E8_UpdEQBefDisposal"
   If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT

   If rcode <= 0 Then
      Call GetResMsg(0, GetMsg(edit_Data_Fail), mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
      Call EndProgram
      GoTo BEFORE_EXIT
   End If
   sData = gSaSc.SASDGetValue(rcode, RET_CODE)
   If val(sData) = RET_DUPLICATE_DATA Or val(sData) = RET_INVALID_PRECONDITION Then
      sData = gSaSc.SASDGetValue(rcode, RET_MSG)
      sDetailThai = gSaSc.SASDGetValue(rcode, RET_MSG_TH)
      Call GetResMsg(0, sDetailThai, sData, vbCritical, MSG_TITLE_CRITICAL)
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

Private Function LoadData(ByRef ErrCode As Long, ByVal sServiceType As String, sCode As String, ByRef blnNotEdit As Boolean) As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim sData As String
   Dim pData() As String
   Dim sFlag As String, sMskDate As String
   Dim sUsrCreate As String, sUsrCreateDate As String
   Dim sUsrUpdate As String, sUsrUpdateDate As String
   Dim sEQ_STATUS As String, sDISPOSAL_DATE As String
   Dim mServiceName As String

   Dim sCancelCnt As String
   Dim cCancel As Integer
   Dim i As Long
   LoadData = False
   mCArray.Clear
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", sServiceType) Then GoTo BEFORE_EXIT
   If sServiceType = "S" Then
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "DISPOSAL_ID", sCode) Then GoTo BEFORE_EXIT
   Else
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "DOC_NO", sCode) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "DISPOSAL_METHOD_ID", gConstDISPOSAL_METHOD_ID_1) Then GoTo BEFORE_EXIT
   End If
   mServiceName = "E8_GetEQBefDisposal"
   If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   If rcode <= 0 Then
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
      Call EndProgram
      GoTo BEFORE_EXIT
   End If
   sData = gSaSc.SASDGetValue(rcode, RET_CODE)
   If val(sData) = RET_DATA_NOT_FOUND Then
      mCGridEx.Rebind
      LoadData = True
      ErrCode = RET_DATA_NOT_FOUND
      Call GetResMsg(0, GetMsg(No_Data_Found, "เลขที่ประกาศ"), , vbInformation, MSG_TITLE_INFORMATION)
      GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSaSc.SASDGetValue(rcode, RET_MSG)
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If

   s_DOC_STATUS = SASDGetValue(gSaSc, rcode, "DOC_STATUS")
   s_SUB_STATUS = SASDGetValue(gSaSc, rcode, "STATUS")
   sCancelCnt = SASDGetValue(gSaSc, rcode, "CANCEL_CNT")
   mRcpBailCnt = val(SASDGetValue(gSaSc, rcode, "RCP_BAIL_CNT"))
   

   txtCANCEL_ANN_REASONALL.Text = SASDGetValue(gSaSc, rcode, "CANCEL_ANN_REASON_H")
   If s_DOC_STATUS = CONST_O Then
      chkCancelAll.value = 0
   ElseIf s_DOC_STATUS = CONST_W Then
      chkCancelAll.value = 1
   End If
   
   txtDoc_No.Text = SASDGetValue(gSaSc, rcode, "DOC_NO")
   txtDoc_No.tag = SASDGetValue(gSaSc, rcode, "DISPOSAL_ID")
   txtYear.Text = SASDGetValue(gSaSc, rcode, "BUDGET_YEAR")
   sMskDate = Trim(SASDGetValue(gSaSc, rcode, "DOC_DATE"))
   If sMskDate <> "" Then
      MskDate(0).Text = ThaiDate(sMskDate, True)
   Else
      MskDate(0).Text = gConstMskDate
   End If
   cboCommittee_min1.Text = SASDGetValue(gSaSc, rcode, "COMMITTEE_MIN1")
   cboCommittee_min2.Text = SASDGetValue(gSaSc, rcode, "COMMITTEE_MIN2")
   cboCommittee_min3.Text = SASDGetValue(gSaSc, rcode, "COMMITTEE_MIN3")
   cboCommittee_Sale1.Text = SASDGetValue(gSaSc, rcode, "COMMITTEE_SALES1")
   cboCommittee_Sale2.Text = SASDGetValue(gSaSc, rcode, "COMMITTEE_SALES2")
   cboCommittee_Sale3.Text = SASDGetValue(gSaSc, rcode, "COMMITTEE_SALES3")
   txtPosition_1.Text = SASDGetValue(gSaSc, rcode, "POSITION_MIN1")
   txtPosition_2.Text = SASDGetValue(gSaSc, rcode, "POSITION_MIN2")
   txtPosition_3.Text = SASDGetValue(gSaSc, rcode, "POSITION_MIN3")
   txtPositionSale1.Text = SASDGetValue(gSaSc, rcode, "POSITION_SALES1")
   txtPositionSale2.Text = SASDGetValue(gSaSc, rcode, "POSITION_SALES2")
   txtPositionSale3.Text = SASDGetValue(gSaSc, rcode, "POSITION_SALES3")
   Call set_optBidType(SASDGetValue(gSaSc, rcode, "BID_TYPE"))
   Call set_optAnnType(SASDGetValue(gSaSc, rcode, "ANN_TYPE"))
   sUsrCreate = SASDGetValue(gSaSc, rcode, "CREATE_USER")
   sUsrCreateDate = SASDGetValue(gSaSc, rcode, "CREATE_DATETIME")
   sUsrUpdate = SASDGetValue(gSaSc, rcode, "UPDATE_USER")
   sUsrUpdateDate = SASDGetValue(gSaSc, rcode, "UPDATE_DATETIME")
   txtCreate_User.Text = sUsrCreate
   txtCreate_DateTime.Text = ThaiDate(sUsrCreateDate)
   txtUpdate_User.Text = sUsrUpdate
   txtUpdate_DateTime.Text = ThaiDate(sUsrUpdateDate)
   out_ANN_SUBJECT = SASDGetValue(gSaSc, rcode, "ANN_SUBJECT")
   txtAnnSubject.Text = out_ANN_SUBJECT
   out_ANN_WISH = SASDGetValue(gSaSc, rcode, "ANN_WISH")
   txtAnnWish.Text = out_ANN_WISH
   out_ANN_ERN_AMT = Format_Number(Trim$(SASDGetValue(gSaSc, rcode, "ANN_ERN_AMT")), 2, False)
   txtAnnErnAmt.Text = out_ANN_ERN_AMT
   out_ANN_SHOW_PLACE = SASDGetValue(gSaSc, rcode, "ANN_SHOW_PLACE")
   txtAnnShowPlace.Text = out_ANN_SHOW_PLACE
   out_ANN_SHOW_PLACE_BY = SASDGetValue(gSaSc, rcode, "ANN_SHOW_PLACE_BY")
   txtAnnShowPlaceby.Text = out_ANN_SHOW_PLACE_BY
   out_ANN_AUCTION_PLACE = SASDGetValue(gSaSc, rcode, "ANN_AUCTION_PLACE")
   txtAnnAuctionPlace.Text = out_ANN_AUCTION_PLACE
   out_ANN_AUCTION_DATETIME = SASDGetValue(gSaSc, rcode, "ANN_AUCTION_DATETIME")
   sMskDate = out_ANN_AUCTION_DATETIME
   If sMskDate <> "" Then
      MskDate(1).Text = ThaiDate(sMskDate, True)
      sMskDate = Trim$(Mid$(sMskDate, 12, 5))
      If sMskDate <> "" Then
         If Trim$(Mid$(sMskDate, 3, 1)) = ":" Then
            mskAuctionTime.Text = sMskDate
         End If
      End If
   Else
      MskDate(1).Text = gConstMskDate
      out_ANN_AUCTION_DATETIME = ""
   End If
   out_ANN_SIGN_NAME = SASDGetValue(gSaSc, rcode, "ANN_SIGN_NAME")
   cboDocName1.Text = out_ANN_SIGN_NAME
   MskAddress.Text = gUser.Org_Code & "-" & gUser.Org_SubCode
   'txtTel.Text = gUser.Org_Tel
   txtDescAdderss.Text = gUser.Org_FullName
   out_ANN_SIGN_POS = SASDGetValue(gSaSc, rcode, "ANN_SIGN_POS")
   txtPostionDonName1.Text = out_ANN_SIGN_POS
   out_ANN_REMARK = SASDGetValue(gSaSc, rcode, "ANN_REMARK")
   txtAnnRemark.Text = out_ANN_REMARK
   out_DETAIL_REMARK = SASDGetValue(gSaSc, rcode, "DETAIL_REMARK")
   chkDetailRemark.value = IIf(Len(out_DETAIL_REMARK) = 0, 0, 1)
   txtDetailRemark.Text = out_DETAIL_REMARK
   
   out_NOTE_ORG_PART = SASDGetValue(gSaSc, rcode, "NOTE_ORG_PART")
   txtSubGov.Text = out_NOTE_ORG_PART
   out_NOTE_SUBJECT = SASDGetValue(gSaSc, rcode, "NOTE_SUBJECT")
   txtSubject.Text = out_NOTE_SUBJECT
   out_NOTE_INFORM = SASDGetValue(gSaSc, rcode, "NOTE_INFORM")
   txtInform.Text = out_NOTE_INFORM
   out_NOTE_APPR_DESC = SASDGetValue(gSaSc, rcode, "NOTE_APPR_DESC")
   txtFollowApporve.Text = out_NOTE_APPR_DESC
   sMskDate = SASDGetValue(gSaSc, rcode, "NOTE_APPR_DATE")
   If sMskDate <> "" Then
      out_NOTE_APPR_DATE = ThaiDate(sMskDate, True)
      MskDate(4).Text = out_NOTE_APPR_DATE
   Else
      MskDate(4).Text = gConstMskDate
      out_NOTE_APPR_DATE = ""
   End If
   out_NOTE_APPR_PROC_DESC = SASDGetValue(gSaSc, rcode, "NOTE_APPR_PROC_DESC")
   txtApprove.Text = out_NOTE_APPR_PROC_DESC
   out_NOTE_APPR_PROC_AMT = Format_Number(Trim$(SASDGetValue(gSaSc, rcode, "NOTE_APPR_PROC_AMT")), 2, False)
   txtAppAmountDetail.Text = out_NOTE_APPR_PROC_AMT
   out_NOTE_COST_AMT = Format_Number(Trim$(SASDGetValue(gSaSc, rcode, "NOTE_COST_AMT")), 2, False)
   txtComEstimateAmt.Text = out_NOTE_COST_AMT
   out_NOTE_BIDDER_NAME = SASDGetValue(gSaSc, rcode, "NOTE_BIDDER_NAME")
   txtResualt.Text = out_NOTE_BIDDER_NAME
   out_NOTE_BIDDER_NO = SASDGetValue(gSaSc, rcode, "NOTE_BIDDER_NO")
   txtAddNo.Text = out_NOTE_BIDDER_NO
   out_NOTE_BIDDER_MOO = SASDGetValue(gSaSc, rcode, "NOTE_BIDDER_MOO")
   txtMoo.Text = out_NOTE_BIDDER_MOO
   out_NOTE_BIDDER_ROAD = SASDGetValue(gSaSc, rcode, "NOTE_BIDDER_ROAD")
   txtRoad.Text = out_NOTE_BIDDER_ROAD
   out_NOTE_BIDDER_TUMBON = SASDGetValue(gSaSc, rcode, "NOTE_BIDDER_TUMBON")
   txtTumbon.Text = out_NOTE_BIDDER_TUMBON
   out_NOTE_BIDDER_AMPHUR = SASDGetValue(gSaSc, rcode, "NOTE_BIDDER_AMPHUR")
   txtDistinct.Text = out_NOTE_BIDDER_AMPHUR
   out_NOTE_BIDDER_PROVINCE = SASDGetValue(gSaSc, rcode, "NOTE_BIDDER_PROVINCE")
   cboConPrv.Text = out_NOTE_BIDDER_PROVINCE
   out_NOTE_BIDDER_PRICE = Format_Number(Trim$(SASDGetValue(gSaSc, rcode, "NOTE_BIDDER_PRICE")), 2, False)
   txtSendPrice.Text = out_NOTE_BIDDER_PRICE
   out_NOTE_SIGN_NAME = SASDGetValue(gSaSc, rcode, "NOTE_SIGN_NAME")
   cboSignName.Text = out_NOTE_SIGN_NAME
   out_NOTE_SIGN_POS = SASDGetValue(gSaSc, rcode, "NOTE_SIGN_POS")
   txtSignPos.Text = out_NOTE_SIGN_POS

'   If val(sCancelCnt) > 0 And s_DOC_STATUS = CONST_DOC_STATUS_C Then
'      lblDocStatus.Caption = "สถานะ - " & DecodeDocStatus("P")
'   Else
'      lblDocStatus.Caption = "สถานะ - " & DecodeDocStatus(s_DOC_STATUS)
'   End If
   lblDocStatus.Caption = "สถานะ - " & DecodeDocStatus(s_DOC_STATUS, s_SUB_STATUS)

   sData = gSaSc.SASDGetValue(rcode, ROW_COUNT)
   Rowcount = val(sData)
   ReDim pData(CONST_COL_COUNT - 1) As String
   mCanEDIT = "True"
   cCancel = 0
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

      If Trim(SASDGetValue_Array(gSaSc, rcode, "P126_ID", i)) <> "" Then
         mCanEDIT = "False"
      End If

      pData(CONST_JN2_ID) = SASDGetValue_Array(gSaSc, rcode, "JN2_ID", i)
      pData(CONST_ESTIMATE_VALUE) = Format_Number(SASDGetValue_Array(gSaSc, rcode, "ESTIMATE_VALUE", i), 2, True)
      pData(CONST_PRICE_MIN) = Format_Number(SASDGetValue_Array(gSaSc, rcode, "PRICE_MIN", i), 2, True)
      pData(CONST_PRICE_INSURANCE) = Format_Number(SASDGetValue_Array(gSaSc, rcode, "ANN_ERN_AMT", i), 2, True)
      pData(CONST_PRICE_SALES) = Format_Number(SASDGetValue_Array(gSaSc, rcode, "PRICE_SALES", i), 2, True)
      pData(CONST_REMARK) = SASDGetValue_Array(gSaSc, rcode, "REMARK", i)
      pData(CONST_DOH_NO) = Format_Machine(pData(CONST_DOH_NO))
      pData(CONST_CANCEL_ANN_REASON) = SASDGetValue_Array(gSaSc, rcode, "CANCEL_ANN_REASON", i)
      pData(CONST_CANCEL_ANN_FLAG) = SASDGetValue_Array(gSaSc, rcode, "CANCEL_ANN_FLAG", i)
      pData(CONST_DISPOSAL_METHOD_ID) = SASDGetValue_Array(gSaSc, rcode, "DETAIL_DISPOSAL_METHOD_ID", i)
      pData(CONST_LAST_EST_PRICE_MIN) = SASDGetValue_Array(gSaSc, rcode, "LAST_EST_PRICE_MIN", i)
      pData(CONST_PRESENT_VALUE) = Format_Number(SASDGetValue_Array(gSaSc, rcode, "PRESENT_VALUE", i), 2, True)
      pData(CONST_STATUS) = SASDGetValue_Array(gSaSc, rcode, "STATUS", i)
'      If pData(CONST_CANCEL_ANN_FLAG) = CONST_Y Then
'         pData(CONST_STATUS) = CONST_Y_DETAIL
'      Else
'         pData(CONST_STATUS) = CONST_N_DETAIL
'      End If

      pData(CONST_CAN_CANCEL) = SASDGetValue_Array(gSaSc, rcode, "CAN_CANCEL", i)
      pData(CONST_REC_BAIL) = SASDGetValue_Array(gSaSc, rcode, "REC_BAIL", i)
      If pData(CONST_CAN_CANCEL) = CONST_N Then
          cCancel = cCancel + 1
      End If
      
      If cCancel > 0 Then
          mCanCANCEL = "False"
      Else
          mCanCANCEL = "True"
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

Private Function DecodeDocStatus(value As String, Optional subStatus As String = "") As String
On Error GoTo ErrHandle
   Select Case value
      Case "O"
         DecodeDocStatus = "สร้างประกาศ" & IIf(mRcpBailCnt > 0, " (ชำระเงินหลักประกันฯ แล้ว)", "")
      Case "W"
         DecodeDocStatus = "ยกเลิกประกาศ" & IIf(optAnnType(1).value, IIf(mRcpBailCnt > 0, " (ชำระเงินหลักประกันฯ แล้ว)", ""), "")
      Case "C"
         Select Case subStatus
            Case "P"
               DecodeDocStatus = "จบการประมูล (ขายบางส่วน)"
            Case "X"
               DecodeDocStatus = "จบการประมูล"
            Case "D"
               DecodeDocStatus = "จบการประมูล (ผู้ซื้อไม่มารับของ)"
            Case Else
               DecodeDocStatus = "จบการประมูล (ชำระครบแล้ว)"
         End Select
         
   End Select

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeDocStatus")
   Err.Raise gErrhandler.LastErrNo, "DecodeDocStatus", gErrhandler.LastErrMsg
End Function

Private Sub txtPriceInsurance_GotFocus()
On Error GoTo ErrHandle
   Call SetReplaceFormatNumberTextBox(txtPriceInsurance, 2, False)
   Call SetHighLightTextBox(txtPriceInsurance)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPriceInsurance_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPriceInsurance_LostFocus()
On Error GoTo ErrHandle
   Call SetReplaceFormatNumberTextBox(txtPriceInsurance, 2, True)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPriceInsurance_LostFocus")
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

Private Sub clear_optBidType()
   optBidType(0).value = False
   optBidType(1).value = False
End Sub

Private Sub set_optBidType(ByVal bidType As String)
   Select Case bidType
      Case "1"
         optBidType(0).value = True
      Case "2"
         optBidType(1).value = True
      Case Else
         Call clear_optBidType
   End Select
End Sub

Private Function get_optBidType() As String
   If optBidType(0).value Then get_optBidType = "1"
   If optBidType(1).value Then get_optBidType = "2"
End Function

Private Sub clear_optAnnType()
   optAnnType(0).value = False
   optAnnType(1).value = False
End Sub

Private Sub set_optAnnType(ByVal AnnType As String)
   Select Case AnnType
      Case "A"
         optAnnType(0).value = True
      Case "D"
         optAnnType(1).value = True
      Case Else
         Call clear_optAnnType
   End Select
End Sub

Private Function get_optAnnType() As String
   If optAnnType(0).value Then get_optAnnType = "A"
   If optAnnType(1).value Then get_optAnnType = "D"
End Function

Private Function get_DocStatus() As String
   If chkCancelAll.value = 1 Then
      get_DocStatus = DOC_STATUS_CANCEL_NOTICE
   Else
      get_DocStatus = DOC_STATUS_NOTICE
   End If
End Function

Private Sub enabled_optBidType(ByVal enabled As Boolean)
   optBidType(0).enabled = enabled
   optBidType(1).enabled = enabled
End Sub

Private Sub enabled_optAnnType(ByVal enabled As Boolean)
   optAnnType(0).enabled = enabled
   optAnnType(1).enabled = enabled
End Sub

Private Sub setTab()
   stbDetail.AddMenu ("รายละเอียดเครื่องจักรกล")
   stbDetail.AddMenu ("รายชื่อคณะกรรมการ")
   stbDetail.AddMenu ("รายละเอียดประกาศขายทอดตลาด")
   stbDetail.ShowMenu
   stbDeal.AddMenu ("รายละเอียดเครื่องจักรกล")
   stbDeal.AddMenu ("รายชื่อคณะกรรมการ")
   stbDeal.AddMenu ("บันทึกข้อความตกลงราคา")
   stbDeal.ShowMenu
End Sub

Public Sub PRINT_Tab_Control_TABDETAIL()
On Error GoTo ErrHandle
   Dim pcon As Collection
   Dim pHwnd As Collection
'   Dim ctl As control
   Dim i As Long
   If Not gConColl Is Nothing And Not gConHwnd Is Nothing Then
      Set pcon = New Collection
      Set pHwnd = New Collection
         If (TypeOf stbDetail Is SmartTab) Then
               stbDetail.DrawImage
               For i = 1 To stbDetail.MenuCount
                  If Not CheckHaveHwnd(stbDetail.hwnd(i - 1)) Then
                     Call pcon.Add(stbDetail)
                     Call pHwnd.Add(stbDetail.hwnd(i - 1))
                  End If
               Next
               Call gConColl.Add(pcon)
               Call gConHwnd.Add(pHwnd)
         End If
      '==========================================
  End If
BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "Refresh_Tab_Control")
    Err.Raise gErrhandler.LastErrNo, "Refresh_Tab_Control", gErrhandler.LastErrMsg
End Sub

Public Sub PRINT_Tab_Control_TABDEAL()
On Error GoTo ErrHandle
   Dim pcon As Collection
   Dim pHwnd As Collection
'   Dim ctl As control
   Dim i As Long
   If Not gConColl Is Nothing And Not gConHwnd Is Nothing Then
      Set pcon = New Collection
      Set pHwnd = New Collection
         If (TypeOf stbDeal Is SmartTab) Then
               stbDeal.DrawImage
               For i = 1 To stbDeal.MenuCount
                  If Not CheckHaveHwnd(stbDeal.hwnd(i - 1)) Then
                     Call pcon.Add(stbDeal)
                     Call pHwnd.Add(stbDeal.hwnd(i - 1))
                  End If
               Next
               Call gConColl.Add(pcon)
               Call gConHwnd.Add(pHwnd)
         End If
      '==========================================
  End If
BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "Refresh_Tab_Control")
    Err.Raise gErrhandler.LastErrNo, "Refresh_Tab_Control", gErrhandler.LastErrMsg
End Sub

Private Function CheckHaveHwnd(pHwnd As Long) As Boolean
   Dim i As Long
   Dim j As Long
   Dim tmpColl As Collection
   CheckHaveHwnd = False
   For i = 1 To gConHwnd.count
      Set tmpColl = gConHwnd.Item(i)
      For j = 1 To tmpColl.count
         If tmpColl.Item(j) = pHwnd Then
            CheckHaveHwnd = True
            Exit Function
         End If
      Next j
      Set tmpColl = Nothing
   Next i
End Function

Private Sub ReplaceData()
   Dim sMskDate As String
   If mScreenMasterMode.Mode <> Add Then
      txtAnnSubject.Text = out_ANN_SUBJECT
      txtAnnWish.Text = out_ANN_WISH
      txtAnnErnAmt.Text = out_ANN_ERN_AMT
      txtAnnShowPlace.Text = out_ANN_SHOW_PLACE
      txtAnnShowPlaceby.Text = out_ANN_SHOW_PLACE_BY
      txtAnnAuctionPlace.Text = out_ANN_AUCTION_PLACE
      sMskDate = Trim(out_ANN_AUCTION_DATETIME)
      If sMskDate <> "" Then
         MskDate(1).Text = ThaiDate(sMskDate, True)
         sMskDate = Trim$(Mid$(sMskDate, 12, 5))
         If sMskDate <> "" Then
            If Trim$(Mid$(sMskDate, 3, 1)) = ":" Then
               mskAuctionTime.Text = sMskDate
            End If
         End If
      Else
         MskDate(1).Text = gConstMskDate
         out_ANN_AUCTION_DATETIME = ""
      End If
      cboDocName1.Text = out_ANN_SIGN_NAME
      MskAddress.Text = gUser.Org_Code & "-" & gUser.Org_SubCode
      'txtTel.Text = gUser.Org_Tel
      txtDescAdderss.Text = gUser.Org_FullName
      txtPostionDonName1.Text = out_ANN_SIGN_POS
      txtAnnRemark.Text = out_ANN_REMARK
      txtSubGov.Text = out_NOTE_ORG_PART
      txtSubject.Text = out_NOTE_SUBJECT
      txtInform.Text = out_NOTE_INFORM
      txtFollowApporve.Text = out_NOTE_APPR_DESC
      sMskDate = Trim(out_NOTE_APPR_DATE)
      If sMskDate <> "" Then
         out_NOTE_APPR_DATE = sMskDate
         MskDate(4).Text = out_NOTE_APPR_DATE
      Else
         MskDate(4).Text = gConstMskDate
         out_NOTE_APPR_DATE = ""
      End If
      txtApprove.Text = out_NOTE_APPR_PROC_DESC
      txtAppAmountDetail.Text = out_NOTE_APPR_PROC_AMT
      txtComEstimateAmt.Text = out_NOTE_COST_AMT
      txtResualt.Text = out_NOTE_BIDDER_NAME
      txtAddNo.Text = out_NOTE_BIDDER_NO
      txtMoo.Text = out_NOTE_BIDDER_MOO
      txtRoad.Text = out_NOTE_BIDDER_ROAD
      txtTumbon.Text = out_NOTE_BIDDER_TUMBON
      txtDistinct.Text = out_NOTE_BIDDER_AMPHUR
      cboConPrv.Text = out_NOTE_BIDDER_PROVINCE
      txtSendPrice.Text = out_NOTE_BIDDER_PRICE
      cboSignName.Text = out_NOTE_SIGN_NAME
      txtSignPos.Text = out_NOTE_SIGN_POS
   End If
End Sub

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
      ListMsg = "ไม่สามารถบันทึกข้อมูลได้ เนื่องจาก มีรายการเครื่องจักรกลอยู่ระหว่างสัญญาเช่า จำนวน " & Rowcount & " รายการ"
   End If

   For i = 1 To Rowcount
      tmp_DOH_NO = Trim$(GetParam(out_DOH_NO, lng_DOH_NO, blnEOF))
      tmp_DOC_NO = Trim$(GetParam(out_DOC_NO, lng_DOC_NO, blnEOF))
      If tmp_DOH_NO <> "" And tmp_DOC_NO <> "" Then
         ListMsg = ListMsg & vbCrLf & Format_Machine(tmp_DOH_NO) & " มีสัญญาเช่าเลขที่ " & tmp_DOC_NO
      End If
   Next i

   If ListMsg <> "" Then
      Call GetResMsg(0, ListMsg, , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   CheckRentBefDisposal = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckRentBefDisposal")
   Err.Raise gErrhandler.LastErrNo, "CheckRentBefDisposal", gErrhandler.LastErrMsg
End Function

Private Sub FillTotalPriceSale(Optional ByVal blnClearData As Boolean = False)
On Error GoTo ErrHandle
   Dim i As Integer
   Dim totPrice As Double

   If blnClearData Then
      txtTotPriceSale.Text = ""
   Else
      totPrice = 0
      If Not mCArray Is Nothing Then
         If mCArray.ItemCount > 0 Then
            For i = 1 To mCArray.ItemCount
               totPrice = totPrice + modUtil.ToDbl(mCArray.data(i, CONST_PRICE_SALES))
            Next i

            txtTotPriceSale.Text = modUtil.Format_Number(CStr(totPrice), 2, True)
         Else
            txtTotPriceSale.Text = ""
         End If
      Else
         txtTotPriceSale.Text = ""
      End If
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillTotalPriceSale")
   Err.Raise gErrhandler.LastErrNo, "FillTotalPriceSale", gErrhandler.LastErrMsg
End Sub

Private Function CheckCommitteeMinSaleDup(Optional ByRef retMsg As String = "") As Boolean
On Error GoTo ErrHandle
   Dim blnDup As Boolean
   Dim strMsg As String

   blnDup = False
   strMsg = ""
   If (Trim$(cboCommittee_min1.Text) <> "" And Trim$(cboCommittee_min2.Text) <> "" And Trim$(cboCommittee_min3.Text) <> "" _
   And Trim$(cboCommittee_Sale1.Text) <> "" And Trim$(cboCommittee_Sale2.Text) <> "" And Trim$(cboCommittee_Sale3.Text) <> "") Then
      If ((Trim$(cboCommittee_min1.Text) = Trim$(cboCommittee_Sale1.Text) _
            Or Trim$(cboCommittee_min1.Text) = Trim$(cboCommittee_Sale2.Text) _
            Or Trim$(cboCommittee_min1.Text) = Trim$(cboCommittee_Sale3.Text)) _
         And (Trim$(cboCommittee_min2.Text) = Trim$(cboCommittee_Sale1.Text) _
            Or Trim$(cboCommittee_min2.Text) = Trim$(cboCommittee_Sale2.Text) _
            Or Trim$(cboCommittee_min2.Text) = Trim$(cboCommittee_Sale3.Text)) _
         And (Trim$(cboCommittee_min3.Text) = Trim$(cboCommittee_Sale1.Text) _
            Or Trim$(cboCommittee_min3.Text) = Trim$(cboCommittee_Sale2.Text) _
            Or Trim$(cboCommittee_min3.Text) = Trim$(cboCommittee_Sale3.Text))) Then
         blnDup = True
         strMsg = "ข้อมูลไม่ถูกต้อง ชื่อกรรมการประเมินราคาขั้นต่ำและชื่อกรรมการขายทอดตลาด ซ้ำกันทั้งหมดไม่ได้"
      Else
         strMsg = ""
      End If
   Else
      strMsg = "ข้อมูลที่นำมาตรวจสอบไม่ถูกต้อง"
   End If

   retMsg = strMsg
   CheckCommitteeMinSaleDup = blnDup
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckCommitteeMinSale")
   Err.Raise gErrhandler.LastErrNo, "CheckCommitteeMinSale", gErrhandler.LastErrMsg
End Function

Private Sub ControlEditDetail(Optional pCanCANCEL As Boolean = True)
On Error GoTo ErrHandle

   Dim sCanCancel As String
   Dim sRecBail As String
   
'   If Not pCanCANCEL Then
   If mScreenMasterMode.Mode = Edit Then
      If mCArray.ItemCount > 0 Then
         sCanCancel = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_CAN_CANCEL))
         sRecBail = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_REC_BAIL))
         
         chkDetailRemark.enabled = True
         chkDetailRemark.ForeColor = IIf(chkDetailRemark.value = 0, &H0&, &HC00000)
         txtDetailRemark.Locked = True And (chkDetailRemark.value = 0)
         
         Select Case sCanCancel
            Case "Y"
               txtPrice_Min.Locked = False
               txtgridRemark.Locked = False Or (chkDetailRemark.value = 1)
               If sRecBail = "Y" Then
                     txtPriceInsurance.Locked = True
               Else
                     txtPriceInsurance.Locked = False
               End If
               chkCancelDetail.enabled = True
               txtCANCEL_ANN_REASON.Locked = (chkCancelDetail.value = 0)
            
               cmdAddDetail.enabled = True
               cmdEditDetail.enabled = True
               cmdDeleteDetail.enabled = True
               
            Case "N"
               If get_optAnnType() = "D" Then
                  txtPrice_Min.Locked = False
                  txtgridRemark.Locked = True
                  txtPriceInsurance.Locked = True
                  chkCancelDetail.enabled = True
                  txtCANCEL_ANN_REASON.Locked = (chkCancelDetail.value = 0)
                  
                  cmdAddDetail.enabled = True
                  cmdEditDetail.enabled = True
                  cmdDeleteDetail.enabled = False
               Else
                  txtPrice_Min.Locked = False
                  txtgridRemark.Locked = False Or (chkDetailRemark.value = 1)
                  txtPriceInsurance.Locked = False
                  chkCancelDetail.enabled = True
                  txtCANCEL_ANN_REASON.Locked = (chkCancelDetail.value = 0)
                  
                  cmdAddDetail.enabled = True
                  cmdEditDetail.enabled = True
                  cmdDeleteDetail.enabled = True
               End If
            Case "C"
               txtPrice_Min.Locked = True
               txtgridRemark.Locked = True
               txtPriceInsurance.Locked = True
               chkCancelDetail.enabled = False
               txtCANCEL_ANN_REASON.Locked = True
               
               cmdAddDetail.enabled = True
               cmdEditDetail.enabled = False
               cmdDeleteDetail.enabled = False
         End Select
      
      Else
         chkDetailRemark.enabled = False
         chkDetailRemark.ForeColor = &H0&
         txtDetailRemark.Locked = True
            
         txtPrice_Min.Locked = True
         txtgridRemark.Locked = True
         txtPriceInsurance.Locked = True
         chkCancelDetail.enabled = False
         txtCANCEL_ANN_REASON.Locked = True
         
         cmdAddDetail.enabled = True
         cmdEditDetail.enabled = False
         cmdDeleteDetail.enabled = False
      End If
      
   ElseIf mScreenMasterMode.Mode = Add Then
         cmdAddDetail.enabled = True
         If mCArray.ItemCount > 0 Then
            chkDetailRemark.enabled = True
            chkDetailRemark.ForeColor = IIf(chkDetailRemark.value = 0, &H0&, &HC00000)
            txtDetailRemark.Locked = True And (chkDetailRemark.value = 0)
         
            cmdEditDetail.enabled = True
            cmdDeleteDetail.enabled = True
            
            txtPrice_Min.Locked = False
            txtgridRemark.Locked = False Or (chkDetailRemark.value = 1)
            txtPriceInsurance.Locked = False
            chkCancelDetail.enabled = True
            txtCANCEL_ANN_REASON.Locked = True And (chkCancelDetail.value = 0)
         Else
            chkDetailRemark.enabled = False
            chkDetailRemark.ForeColor = &H0&
            txtDetailRemark.Locked = True
            
            cmdEditDetail.enabled = False
            cmdDeleteDetail.enabled = False
            
            txtPrice_Min.Locked = True
            txtgridRemark.Locked = True
            txtPriceInsurance.Locked = True
            chkCancelDetail.enabled = False
            txtCANCEL_ANN_REASON.Locked = True
         End If
         
   End If
      
      
      
      
'      For Each UI In Controls
'         If TypeOf UI Is SmartTextBox Then
'            If UI.name <> txtgridRemark.name Or UI.name <> txtCANCEL_ANN_REASON.name Or UI.name <> txtPriceInsurance.name Then
'               UI.Locked = True
'            End If
'         ElseIf TypeOf UI Is MaskEdBox Then
'            UI.enabled = False
'         ElseIf TypeOf UI Is CommandButton Then
'            If UI.name = cmdAddDetail.name Or UI.name = cmdDeleteDetail.name Then
'               UI.enabled = False
'            ElseIf UI.name = "cmdFind" Then
'               UI.enabled = False
'            End If
'         ElseIf TypeOf UI Is ComboSelect Then
'            UI.enabled = False
'         ElseIf TypeOf UI Is CheckBox Then
'            If UI.name <> chkCancelDetail.name Then
'               UI.enabled = False
'            End If
'         End If
'      Next
'
'      Call enabled_optBidType(pCanCANCEL)
'      Call enabled_optAnnType(False)
'   End If
   
'   If mScreenMasterMode.Mode = Ready Or mScreenMasterMode.Mode = Initial Then
'        txtDoc_No.Locked = False
'        cmdFind(0).enabled = True
'   ElseIf mScreenMasterMode.Mode = Add Then
'        txtDoc_No.Locked = False
'        cmdFind(0).enabled = False
'   ElseIf mScreenMasterMode.Mode = Edit Then
'       If mRcpBailCnt > 0 Then
'            txtDoc_No.Locked = True
'       Else
'            txtDoc_No.Locked = False
'       End If
'       cmdFind(0).enabled = False
'   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ControlEditDetail")
   Err.Raise gErrhandler.LastErrNo, "ControlEditDetail", gErrhandler.LastErrMsg
End Sub
