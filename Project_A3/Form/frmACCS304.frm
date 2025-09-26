VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmACCS304 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   8400
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   15360
   LinkTopic       =   "Form1"
   ScaleHeight     =   8400
   ScaleWidth      =   15360
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdAddRv 
      Caption         =   "จัดทำใบรับใบสำคัญ"
      Height          =   375
      Left            =   6090
      TabIndex        =   65
      Top             =   6705
      Width           =   1550
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2280
      TabIndex        =   15
      Top             =   6705
      Width           =   1100
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1140
      TabIndex        =   14
      Top             =   6705
      Width           =   1100
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   3420
      TabIndex        =   16
      Top             =   6705
      Width           =   1100
   End
   Begin VB.Frame fraMain 
      BackColor       =   &H00FFFFFF&
      Height          =   6720
      Left            =   0
      TabIndex        =   21
      Top             =   0
      Width           =   11715
      Begin EMS_Control.SmartTab SmartTab 
         Height          =   375
         Left            =   150
         TabIndex        =   62
         ToolTipText     =   "..."
         Top             =   3240
         Width           =   5715
         _ExtentX        =   10081
         _ExtentY        =   661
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
      Begin VB.Frame fraUser 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   495
         Left            =   60
         TabIndex        =   22
         Top             =   6180
         Width           =   11535
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   600
            TabIndex        =   23
            TabStop         =   0   'False
            Top             =   120
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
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
         Begin EMS.SmartTextBox txtCreateDatetime 
            Height          =   315
            Left            =   3300
            TabIndex        =   24
            TabStop         =   0   'False
            Top             =   135
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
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
            Left            =   6240
            TabIndex        =   25
            TabStop         =   0   'False
            Top             =   135
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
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
            Left            =   9300
            TabIndex        =   26
            TabStop         =   0   'False
            Top             =   135
            Width           =   2175
            _ExtentX        =   3836
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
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
         Begin VB.Label lblUpdateUser 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5520
            TabIndex        =   30
            Top             =   180
            Width           =   735
         End
         Begin VB.Label lblUpdateDatetime 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8340
            TabIndex        =   29
            Top             =   180
            Width           =   915
         End
         Begin VB.Label lblCreateDatetime 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2640
            TabIndex        =   28
            Top             =   180
            Width           =   855
         End
         Begin VB.Label lblCreateUser 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   60
            TabIndex        =   27
            Top             =   180
            Width           =   555
         End
      End
      Begin VB.Frame fraHeader 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   3195
         Left            =   210
         TabIndex        =   31
         Top             =   120
         Width           =   11325
         Begin VB.ComboBox cboBorrowReceiveType 
            Height          =   315
            Left            =   1680
            Style           =   2  'Dropdown List
            TabIndex        =   85
            Top             =   2760
            Width           =   1455
         End
         Begin VB.ComboBox cboBank 
            Height          =   315
            Left            =   4125
            Style           =   2  'Dropdown List
            TabIndex        =   80
            Top             =   2760
            Width           =   3285
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   3
            Left            =   6540
            Style           =   1  'Graphical
            TabIndex        =   76
            TabStop         =   0   'False
            Top             =   1500
            Width           =   375
         End
         Begin VB.OptionButton optBorrowType 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ยืมไปราชการ"
            Height          =   345
            Index           =   1
            Left            =   3300
            TabIndex        =   75
            Top             =   1500
            Width           =   1365
         End
         Begin VB.OptionButton optBorrowType 
            BackColor       =   &H00FFFFFF&
            Caption         =   "เงินทดรองจ่าย"
            Height          =   345
            Index           =   0
            Left            =   1680
            TabIndex        =   73
            Top             =   1500
            Width           =   1605
         End
         Begin MSMask.MaskEdBox mskDocNo 
            Height          =   315
            Left            =   1680
            TabIndex        =   2
            Top             =   420
            Width           =   1725
            _ExtentX        =   3043
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            PromptChar      =   "_"
         End
         Begin VB.CommandButton cmdDocNo 
            Caption         =   "..."
            Height          =   315
            Left            =   3430
            TabIndex        =   71
            TabStop         =   0   'False
            Top             =   420
            Width           =   375
         End
         Begin VB.CheckBox chkCompleteFlag 
            BackColor       =   &H00FFFFFF&
            Caption         =   "คืนเงินครบแล้ว"
            Height          =   315
            Left            =   7155
            TabIndex        =   5
            Top             =   45
            Width           =   1740
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   0
            Left            =   5865
            Style           =   1  'Graphical
            TabIndex        =   4
            TabStop         =   0   'False
            Top             =   420
            Width           =   375
         End
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   315
            Left            =   2370
            TabIndex        =   1
            TabStop         =   0   'False
            Top             =   45
            Width           =   375
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   0
            Left            =   4740
            TabIndex        =   3
            Top             =   420
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Left            =   2775
            TabIndex        =   32
            TabStop         =   0   'False
            Top             =   45
            Width           =   3465
            _ExtentX        =   6112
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
         Begin MSMask.MaskEdBox mskOrgCode 
            Height          =   315
            Left            =   1680
            TabIndex        =   0
            Top             =   45
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtBorrowAmt 
            Height          =   315
            Left            =   1680
            TabIndex        =   7
            Top             =   2400
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox txtBorrowPos 
            Height          =   315
            Left            =   7530
            TabIndex        =   39
            Top             =   795
            Width           =   2865
            _ExtentX        =   5054
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox txtDueDate 
            Height          =   315
            Left            =   9390
            TabIndex        =   42
            TabStop         =   0   'False
            Top             =   2400
            Width           =   1005
            _ExtentX        =   1773
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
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
         Begin EMS.SmartTextBox txtBorrowDesc 
            Height          =   495
            Left            =   1680
            TabIndex        =   6
            Top             =   1845
            Width           =   8715
            _ExtentX        =   15372
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox txtApproveAmt 
            Height          =   315
            Left            =   5640
            TabIndex        =   8
            Top             =   2400
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.ComboSelect cboBorrowName 
            Height          =   315
            Left            =   1680
            TabIndex        =   68
            Top             =   795
            Width           =   4575
            _ExtentX        =   8070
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
            RoleName        =   "ผู้ยืม"
         End
         Begin MSMask.MaskEdBox mskCardID 
            Height          =   315
            Left            =   1680
            TabIndex        =   69
            Top             =   1170
            Width           =   1695
            _ExtentX        =   2990
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   17
            Mask            =   "#-####-#####-##-#"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   3
            Left            =   5430
            TabIndex        =   77
            Top             =   1500
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskBookNo 
            Height          =   315
            Left            =   8955
            TabIndex        =   81
            Top             =   2760
            Width           =   1440
            _ExtentX        =   2540
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            PromptChar      =   "_"
         End
         Begin VB.Label lblBorrowReceiveType 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "วิธีรับเงินยืม  "
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   675
            TabIndex        =   84
            Top             =   2760
            Width           =   945
         End
         Begin VB.Label lblBookNo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่บัญชีธนาคาร"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   7620
            TabIndex        =   83
            Top             =   2760
            Width           =   1260
         End
         Begin VB.Label lblBank 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ธนาคาร"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3495
            TabIndex        =   82
            Top             =   2760
            Width           =   555
         End
         Begin VB.Label lblArriveDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "กลับวันที่"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   4650
            TabIndex        =   78
            Top             =   1530
            Width           =   705
         End
         Begin VB.Label lblBorrowType 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประเภทเงินยืม  "
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   510
            TabIndex        =   74
            Top             =   1560
            Width           =   1125
         End
         Begin VB.Label lblStatus 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "สถานะ - "
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   10080
            TabIndex        =   72
            Top             =   105
            Width           =   600
         End
         Begin VB.Label lblCardID 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขประจำตัวประชาชน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   75
            TabIndex        =   70
            Top             =   1170
            Width           =   1560
         End
         Begin VB.Label lblBorrowDesc 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รายละเอียดค่าใช้จ่าย"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   180
            TabIndex        =   59
            Top             =   1845
            Width           =   1455
         End
         Begin VB.Label lblDueDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "กำหนดส่งคืน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   8400
            TabIndex        =   45
            Top             =   2400
            Width           =   900
         End
         Begin VB.Label lblApproveAmt 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "จำนวนเงินที่อนุมัติ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   4275
            TabIndex        =   44
            Top             =   2400
            Width           =   1290
         End
         Begin VB.Label lblBaht 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "บาท"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   1
            Left            =   7170
            TabIndex        =   43
            Top             =   2400
            Width           =   285
         End
         Begin VB.Label lblBaht 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "บาท"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   0
            Left            =   3240
            TabIndex        =   41
            Top             =   2400
            Width           =   285
         End
         Begin VB.Label lblBorrowPos 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ตำแหน่ง "
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   6810
            TabIndex        =   40
            Top             =   795
            Width           =   645
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หน่วยงาน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   945
            TabIndex        =   37
            Top             =   30
            Width           =   690
         End
         Begin VB.Label lblDocNo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่สัญญาการยืมเงิน"
            ForeColor       =   &H000000FF&
            Height          =   195
            Left            =   90
            TabIndex        =   36
            Top             =   420
            Width           =   1545
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สัญญา "
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   0
            Left            =   3900
            TabIndex        =   35
            Top             =   420
            Width           =   795
         End
         Begin VB.Label lblBorrowName 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชื่อผู้ยืม "
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1080
            TabIndex        =   34
            Top             =   795
            Width           =   555
         End
         Begin VB.Label lblBorrowAmt 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "จำนวนเงินขอยืม "
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   420
            TabIndex        =   33
            Top             =   2400
            Width           =   1200
         End
      End
      Begin VB.Frame fraTab 
         BackColor       =   &H00E8EFE0&
         Height          =   2595
         Index           =   0
         Left            =   150
         TabIndex        =   57
         Top             =   3600
         Width           =   11415
         Begin VB.CommandButton cmdDetailAccount 
            Caption         =   "รายละเอียดการลงบัญชี"
            Height          =   375
            Left            =   8100
            TabIndex        =   79
            Top             =   480
            Width           =   1905
         End
         Begin VB.CheckBox chkBorrow 
            BackColor       =   &H00E8EFE0&
            Caption         =   "บันทึกรับเงินยืม"
            Height          =   195
            Left            =   210
            TabIndex        =   67
            Top             =   510
            Width           =   1635
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   2
            Left            =   7170
            Style           =   1  'Graphical
            TabIndex        =   12
            TabStop         =   0   'False
            Top             =   510
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   1
            Left            =   4290
            Style           =   1  'Graphical
            TabIndex        =   10
            TabStop         =   0   'False
            Top             =   510
            Width           =   375
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   1
            Left            =   3180
            TabIndex        =   9
            Top             =   510
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   2
            Left            =   6060
            TabIndex        =   11
            Top             =   510
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "กำหนดส่งคืน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   2
            Left            =   5100
            TabIndex        =   63
            Top             =   510
            Width           =   900
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่รับเงินยืม"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   -1  'True
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   1
            Left            =   2130
            TabIndex        =   58
            Top             =   510
            Width           =   990
         End
      End
      Begin VB.Frame fraTab 
         BackColor       =   &H00E8EFE0&
         Height          =   2595
         Index           =   1
         Left            =   150
         TabIndex        =   38
         Top             =   3600
         Width           =   11415
         Begin VB.Frame fraReturnDetail 
            BackColor       =   &H00E8EFE0&
            Height          =   975
            Left            =   120
            TabIndex        =   47
            Top             =   1470
            Width           =   11175
            Begin EMS.SmartTextBox txtRvNo 
               Height          =   315
               Left            =   8715
               TabIndex        =   53
               TabStop         =   0   'False
               Top             =   180
               Width           =   1545
               _ExtentX        =   2725
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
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
            Begin EMS.SmartTextBox txtRcpNo 
               Height          =   315
               Left            =   8715
               TabIndex        =   55
               TabStop         =   0   'False
               Top             =   540
               Width           =   1545
               _ExtentX        =   2725
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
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
            Begin EMS.SmartTextBox txtRvAmt 
               Height          =   315
               Left            =   4935
               TabIndex        =   60
               TabStop         =   0   'False
               Top             =   180
               Width           =   1545
               _ExtentX        =   2725
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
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
            Begin EMS.SmartTextBox txtRcpAmt 
               Height          =   315
               Left            =   4935
               TabIndex        =   61
               TabStop         =   0   'False
               Top             =   540
               Width           =   1545
               _ExtentX        =   2725
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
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
            Begin EMS.SmartTextBox txtRefDocDate 
               Height          =   315
               Left            =   1530
               TabIndex        =   64
               TabStop         =   0   'False
               Top             =   180
               Width           =   1005
               _ExtentX        =   1773
               _ExtentY        =   556
               Alignment       =   2
               BorderStyle     =   0
               BorderColor     =   0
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
            Begin VB.Label lblRcpNo 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "เลขที่ใบเสร็จรับเงิน"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   7260
               TabIndex        =   56
               Top             =   540
               Width           =   1365
            End
            Begin VB.Label lblRvNo 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "เลขที่ใบรับใบสำคัญ"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   7275
               TabIndex        =   54
               Top             =   180
               Width           =   1350
            End
            Begin VB.Label lblBaht 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "บาท"
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   3
               Left            =   6540
               TabIndex        =   52
               Top             =   540
               Width           =   285
            End
            Begin VB.Label lblRcpAmt 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "ชดใช้เป็นเงินสด"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   3675
               TabIndex        =   51
               Top             =   540
               Width           =   1170
            End
            Begin VB.Label lblBaht 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "บาท"
               ForeColor       =   &H00000000&
               Height          =   195
               Index           =   2
               Left            =   6540
               TabIndex        =   50
               Top             =   180
               Width           =   285
            End
            Begin VB.Label lblRvAmt 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00E8EFE0&
               Caption         =   "ชดใช้เป็นใบสำคัญ"
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   3540
               TabIndex        =   49
               Top             =   180
               Width           =   1305
            End
            Begin VB.Label lblRefDocDate 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่ "
               ForeColor       =   &H00000000&
               Height          =   195
               Left            =   1125
               TabIndex        =   48
               Top             =   180
               Width           =   360
            End
         End
         Begin GridEX20.GridEX grdData 
            Height          =   1215
            Left            =   120
            TabIndex        =   46
            Top             =   240
            Width           =   11175
            _ExtentX        =   19711
            _ExtentY        =   2143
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
            FormatStyle(1)  =   "frmACCS304.frx":0000
            FormatStyle(2)  =   "frmACCS304.frx":015C
            FormatStyle(3)  =   "frmACCS304.frx":020C
            FormatStyle(4)  =   "frmACCS304.frx":02C0
            FormatStyle(5)  =   "frmACCS304.frx":0398
            FormatStyle(6)  =   "frmACCS304.frx":0450
            FormatStyle(7)  =   "frmACCS304.frx":0530
            ImageCount      =   0
            PrinterProperties=   "frmACCS304.frx":0550
         End
      End
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   13
      Top             =   6705
      Width           =   1100
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10615
      TabIndex        =   18
      Top             =   6705
      Width           =   1100
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10615
      TabIndex        =   20
      Top             =   6705
      Width           =   1100
   End
   Begin VB.CommandButton cmdSearchBorrow 
      Caption         =   "ทะเบียนคุมบัญชีย่อยลูกหนี้เงินรองจ่าย"
      Height          =   375
      Left            =   7675
      TabIndex        =   17
      Top             =   6705
      Width           =   2900
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9475
      TabIndex        =   19
      Top             =   6705
      Width           =   1100
   End
   Begin VB.CommandButton cmdBorrow 
      Caption         =   "บันทึกรับเงินยืม"
      Height          =   375
      Left            =   4740
      TabIndex        =   66
      Top             =   6705
      Width           =   1300
   End
End
Attribute VB_Name = "frmACCS304"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS304"
Private Const SCREEN_ID = "ACCS304"
Private Const TITLE_NAME = "เงินยืมทดรองจ่าย"

Private Enum GCOL
   C_SEQUENCE
   C_REF_DOC_DATE
   C_RV_AMT
   C_RV_NO
   C_RCP_AMT
   C_RCP_NO
   C_CHEQUE_NO
   C_FLAG_RCP
   C_REF_DOC_ID
   C_COUNT
End Enum

Private Enum GCOL_JR
   C_JR_JOURNAL_DESC
   C_JR_EF_TYPE
   C_JR_BUDGET_YEAR
   C_JR_ACC_ID
   C_JR_JR_FLAG
   C_JR_JR_AMT
   C_JR_COUNT
End Enum

Private Const CA_TAB_BORROW = 0
Private Const CA_TAB_RV_AND_BORROW_RECEIPT = 1
Private Const CA_DOC_DATE = 0
Private Const CA_RECEIVE_DATE = 1
Private Const CA_DUE_DATE = 2
Private Const CA_ARRIVE_DATE = 3

Private Const IDX_BORROW_RECEIVE_TYPE_CS = 1
Private Const IDX_BORROW_RECEIVE_TYPE_TF = 2

Private Const BORROW_RECEIVE_TYPE_CS = "CS"
Private Const BORROW_RECEIVE_TYPE_TF = "TF"

Private Const SVO_HEADER = 1
Private Const SVO_DETAIL_BORROW = 2
Private Const SVO_COMPLETE_FLAG = 3
Private Const SVO_CANCEL_BORROW = 4

Private Const TAB_BORROW_NAME = "รายละเอียดการรับเงินยืม"
Private Const TAB_RV_AND_BORROW_RECEIPT_NAME = "รายละเอียดการชดใช้เงินยืม"

Private Const CHK_BORROW_NAME_YES = "Y"
Private Const CHK_BORROW_NAME_NO = "N"
Private Const EX_FLAG = "Y"

Private Const FIELD_DOC_NO = "DOC_NO"

Private mCArray As CgrdArray
Private mCGridEX As CGridEX
Private mCArrayJournal As CgrdArray

Private mMainMode As Enum_ScrMode
Private mEditMode As Integer

Private mClsJournal As clsAccJournal
Private mBorrowID As String
Private mDocStatus As String
Private mTmpDocNo As String
Private mExFlag As Boolean
Private mReceiveDate As String
Private mStatus As String
Private mArrayBank As CgrdArray

Private Sub cmdDetailAccount_Click()
On Error GoTo ErrHandle
Dim frm As frmACCL06
Dim frm2 As frmJournalTracking
   If Not mLock.LockUI Then
      Exit Sub
   End If

Set frm = New frmACCL06
   If cboBorrowReceiveType.listindex = IDX_BORROW_RECEIVE_TYPE_TF Then frm.P_NOT_SELECT_OWN = True
   Load frm
   frm.Show vbModal
   
  If Not frm.SelectCancel Then
      Set frm2 = New frmJournalTracking
         frm2.P_ORG_ID = gUser.ORG_ID
         frm2.P_ORG_CENTER = gUser.ORG_CENTER
         frm2.P_DOC_TYPE = "A300"
         frm2.P_DOC_ID = mBorrowID
         frm2.P_SERVICE_OPTION = frm.ServiceOption
         frm2.P_APP_CODE = "A3"
         Load frm2
         Call Openform_Child(frm2, frmMain.hWnd, True)
   End If
 
BEFORE_EXIT:
   Unload frm
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDetailAccount_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'###############################################
'##                                              Property                                                    ##
'###############################################

'###############################################
'##                                          Form Event                                                  ##
'###############################################

Private Sub Form_Activate()
On Error GoTo ErrHandle
   
   frmMain.cStatusBar1.FormNo = Me.tag
   frmMain.lblScreenName.Caption = TITLE_NAME
   Call Refresh_Tab_Control(Me)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   
   Call InitialGrid
   Call SetControlProperty
   Call SetTabIndex
   Call InitialData
   cmdDetailAccount.Visible = False
   cmdDetailAccount.Enabled = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'###############################################
'##                                Command Button Event                                    ##
'###############################################

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   
   Call ClearData
   
   mMainMode = Add
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   
   If mskDate(CA_RECEIVE_DATE).Text <> gConstMskDate And mskDate(CA_DUE_DATE).Text <> gConstMskDate Then
      mEditMode = SVO_COMPLETE_FLAG
   Else
      mEditMode = SVO_HEADER
   End If
   
   mMainMode = edit
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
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
   
   If MsgBox(GetMsg(Delete_Data_Confirm, "เงินยืมทดรองจ่าย"), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   If Not DeleteBorrow Then
      GoTo BEFORE_EXIT
   End If
   
   Call ClearData
   
   mMainMode = Initial
   Call SetMode(Me, mMainMode)
   Call SetLocalMode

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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call SearchClick
   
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

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Select Case mMainMode
      Case Add
         If Not ValidateHeader Then
            GoTo BEFORE_EXIT
         End If
         
         mExFlag = False
         If Not InsertBorrow(True) Then
            GoTo BEFORE_EXIT
         End If
         
         If mExFlag Then
            If Not InsertBorrow Then
               GoTo BEFORE_EXIT
            End If
         End If
         
         'Call ClearData(True)
         
      Case edit
         Select Case mEditMode
            Case SVO_HEADER
               If Not ValidateHeader Then
                  GoTo BEFORE_EXIT
               End If
               
               mExFlag = False
               If Not UpdateBorrow(True) Then
                  GoTo BEFORE_EXIT
               End If
               
               If mExFlag Then
                  If Not UpdateBorrow Then
                     GoTo BEFORE_EXIT
                  End If
               End If
               
            Case SVO_DETAIL_BORROW
               If Not ValidateDetailBorrow Then
                  GoTo BEFORE_EXIT
               End If
               
               If chkBorrow.value = CHK_TRUE Then
                  If Not LookUpAccJournal Then
                     GoTo BEFORE_EXIT
                  End If
               End If
               
               If Not UpdateBorrow Then
                  GoTo BEFORE_EXIT
               End If
               
               Call ClearData(True)
               
            Case SVO_COMPLETE_FLAG
               If Not UpdateBorrow Then
                  GoTo BEFORE_EXIT
               End If
               
         End Select
   End Select
   
   If Not GetBorrow Then
      GoTo BEFORE_EXIT
   End If
   
   mMainMode = Ready
   Call SetMode(Me, mMainMode)
   Call SetLocalMode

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

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Select Case mMainMode
      Case Add
         Call ClearData
         mMainMode = Initial
         
      Case edit
         mskDocNo.Text = mTmpDocNo
         Call ClearData(True)
         
         If Not GetBorrow Then
            GoTo BEFORE_EXIT
         End If
         
         mMainMode = Ready
         
   End Select
   
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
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

Private Sub cmdAddRv_Click()
On Error GoTo ErrHandle
   
   Dim frmRv As frmACCS305
   
   Set frmRv = New frmACCS305
   frmRv.P_FROM_ACCS304 = True
   frmRv.P_BORROW_NO = mskDocNo.Text
   Load frmRv
   Call Openform_Child(frmRv, frmMain.hWnd, True)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAddRv_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdBorrow_Click()
On Error GoTo ErrHandle

   If cboBorrowReceiveType.listindex = IDX_BORROW_RECEIVE_TYPE_TF Then
      MsgBox ("การบันทึกรับเงินยืม ที่มีวิธีรับเงินยืมเป็นการโอนเงิน ต้องบันทีกโอนเงิน ที่หน้าจอบันทึกนำฝากเงิน - ถอนเงิน เท่านั้น"), vbExclamation, MSG_TITLE_EXCLAMATION

      GoTo BEFORE_EXIT
'      Dim frm As frmACCS309
'
'      Set frm = New frmACCS309
'      Load frm
'      Call Openform_Child(frm, frmMain.hWnd, True)
   Else
      mEditMode = SVO_DETAIL_BORROW
      mMainMode = edit
      Call SetMode(Me, mMainMode)
      Call SetLocalMode
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdRecieve_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSearchBorrow_Click()
On Error GoTo ErrHandle
   
   Dim frmSearch As frmACCS365
   
   Set frmSearch = New frmACCS365
   frmSearch.P_DOC_NO = mskDocNo.Text
   frmSearch.P_CARD_ID = mskCardID.Text
   frmSearch.P_OFFICER_NAME = cboBorrowName.Text
   frmSearch.P_FROM_ACCS304 = True
   Load frmSearch
   Call Openform_Child(frmSearch)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearchBorrow_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrg_Click()
On Error GoTo ErrHandle
   
   Call OnCmdOrgClick(mskOrgCode, txtOrgName)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDocNo_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SearchClick
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDocNo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   
   Call ClickCalendar(mskDate(Index))
   
   mLock.UnlockUI
   If mskDate(Index).Enabled Then
      mskDate(Index).SetFocus
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


'###############################################
'##                                     Common Event                                               ##
'###############################################

Private Sub chkBorrow_Click()
On Error GoTo ErrHandle
   
   If chkBorrow.value = CHK_TRUE Then
      mskDate(CA_RECEIVE_DATE).Enabled = True
      cmdDate(CA_RECEIVE_DATE).Enabled = True
      mskDate(CA_DUE_DATE).Enabled = True
      cmdDate(CA_DUE_DATE).Enabled = True
      
      lblDate(CA_RECEIVE_DATE).ForeColor = CONST_TEXT_BLUE
      lblDate(CA_DUE_DATE).ForeColor = CONST_TEXT_BLUE
   Else
      mskDate(CA_RECEIVE_DATE).Text = gConstMskDate
      mskDate(CA_DUE_DATE).Text = gConstMskDate
      
      mskDate(CA_RECEIVE_DATE).Enabled = False
      cmdDate(CA_RECEIVE_DATE).Enabled = False
      mskDate(CA_DUE_DATE).Enabled = False
      cmdDate(CA_DUE_DATE).Enabled = False
      
      lblDate(CA_RECEIVE_DATE).ForeColor = CONST_TEXT_BLACK
      lblDate(CA_DUE_DATE).ForeColor = CONST_TEXT_BLACK
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkBorrow_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboBorrowName_Change()
On Error GoTo ErrHandle
   
   Dim strTmp As String
   
   txtBorrowPos.Text = cboBorrowName.Text2
   strTmp = cboBorrowName.CardID
   mskCardID.Text = IIf(Len(strTmp) = 0, gConstCardIDFormat, Format_CardID(strTmp))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboBorrowName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboBorrowName_Click()
On Error GoTo ErrHandle
   
   Dim strTmp As String
   
   txtBorrowPos.Text = cboBorrowName.Text2
   strTmp = cboBorrowName.CardID
   mskCardID.Text = IIf(Len(strTmp) = 0, gConstCardIDFormat, Format_CardID(strTmp))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboBorrowName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboBorrowReceiveType_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then Exit Sub

   Call SetOptionBorrowReceiveType(True)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboBorrowReceiveType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboBank_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then Exit Sub
   Dim sAccountStyle As String
   Dim sAccountFormat As String

   Call GetListIndexByText(cboBank)
   If cboBank.listindex < 0 Then GoTo BEFORE_EXIT
   Call GetAccountFormat(cboBank, sAccountStyle, sAccountFormat)
   mskBookNo.Mask = sAccountFormat
   mskBookNo.Text = sAccountStyle
   Call SetOptionBorrowReceiveType(True)
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboBank_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_SelectionChange()
On Error GoTo ErrHandle
   
   Call FillData
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_SelectionChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskCardID_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightMaskEdBox(mskCardID)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskCardID_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle
   
   If Index = CA_RECEIVE_DATE Then
      If Len(mskDate(CA_RECEIVE_DATE).Text) <> 10 Then
         mskDate(CA_DUE_DATE).Text = gConstMskDate
         GoTo BEFORE_EXIT
      End If
      Call ComputeDueDate
   ElseIf Index = CA_ARRIVE_DATE Then
      If Len(mskDate(CA_ARRIVE_DATE).Text) <> 10 Then
         GoTo BEFORE_EXIT
      End If
      If Len(mskDate(CA_RECEIVE_DATE).Text) <> 10 Then
         GoTo BEFORE_EXIT
      End If
      Call ComputeDueDate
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

Private Sub ComputeDueDate()
On Error GoTo ErrHandle
   Dim receiveDate As String

   If Not AccValidate_Date(mskDate(CA_RECEIVE_DATE).Text, lblRefDocDate.Caption, True, True, False) Then
      GoTo BEFORE_EXIT
   End If
   If optBorrowType(0).value = True Then
      receiveDate = AddDate(DateDMY2YMD(mskDate(CA_RECEIVE_DATE).Text), 29)
   Else
      If Not AccValidate_Date(mskDate(CA_ARRIVE_DATE).Text, lblRefDocDate.Caption, True, False, False) Then
         GoTo BEFORE_EXIT
      End If
      receiveDate = AddDate(DateDMY2YMD(mskDate(CA_ARRIVE_DATE).Text), 15)
   End If
   mskDate(CA_DUE_DATE).Text = ThaiDate(receiveDate)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ComputeArriveDate")
   Err.Raise gErrhandler.LastErrNo, "ComputeArriveDate", gErrhandler.LastErrMsg
End Sub

Private Sub mskDate_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo ErrHandle
   If KeyAscii <> vbEnter Then
      GoTo BEFORE_EXIT
   End If
   If Index = CA_RECEIVE_DATE Then
      If Len(mskDate(CA_RECEIVE_DATE).Text) <> 10 Then
         GoTo BEFORE_EXIT
      End If
      Call ComputeDueDate
   ElseIf Index = CA_ARRIVE_DATE Then
      If Len(mskDate(CA_ARRIVE_DATE).Text) <> 10 Then
         GoTo BEFORE_EXIT
      End If
      If Len(mskDate(CA_RECEIVE_DATE).Text) <> 10 Then
         GoTo BEFORE_EXIT
      End If
      Call ComputeDueDate
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDocNo_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then GoTo BEFORE_EXIT
   
   If mMainMode = Ready Then
      Call ClearData(True)
      mMainMode = Initial
      Call SetMode(Me, mMainMode)
      Call SetLocalMode
      If mskDocNo.Enabled Then
         mLock.UnlockUI
         mskDocNo.SetFocus
      End If
      mskDocNo.SelStart = Len(mskDocNo.Text)
      
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDocNo_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightMaskEdBox(mskDocNo)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDocNo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDocNo_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If mMainMode <> Initial And mMainMode <> Ready Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CheckKeyPress_Permission(cmdSearch.tag, vbKeyReturn) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Org_Ex(mskOrgCode, txtOrgName, lblOrg.Caption, True) Then
      mLock.UnlockUI
      If mskOrgCode.Enabled Then
         mskOrgCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(mskDocNo.Text) = 0 Then
      MsgBox GetMsg(Missing_Data, lblDocNo.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If mskDocNo.Enabled Then
         mskDocNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not GetBorrow Then
      mLock.UnlockUI
      If mskDocNo.Enabled Then
         mskDocNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   mMainMode = Ready
   Call SetMode(Me, mMainMode)
   Call SetLocalMode

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDocNo_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_Change()
On Error GoTo ErrHandle
   
   txtOrgName.Text = ""
   mskOrgCode.tag = ""
   
   If mMainMode = Ready Then
      Call ClearData(True)
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightMaskEdBox(mskOrgCode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim clsOrg As clsOrg
   
   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   Set clsOrg = New clsOrg
   If Not GetOrg_Acc(clsOrg, mskOrgCode) Then
      GoTo BEFORE_EXIT
   End If
   
   mskOrgCode.Text = clsOrg.ORG_FULLCODE
   txtOrgName.Text = clsOrg.ORG_NAME
   mskOrgCode.tag = clsOrg.ORG_ID

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optBorrowType_Click(Index As Integer)
   If Index = 0 Then
      lblArriveDate.ForeColor = CONST_TEXT_BLACK
      mskDate(3).Enabled = False
      cmdDate(3).Enabled = False
      mskDate(CA_ARRIVE_DATE).Text = gConstMskDate
   ElseIf Index = 1 Then
      lblArriveDate.ForeColor = CONST_TEXT_BLUE
      mskDate(3).Enabled = True
      cmdDate(3).Enabled = True
   End If
End Sub

Private Sub SmartTab_Click(Index As Integer)
On Error GoTo ErrHandle
   
   Select Case Index
      Case CA_TAB_BORROW
         fraTab(CA_TAB_BORROW).Visible = True
         fraTab(CA_TAB_RV_AND_BORROW_RECEIPT).Visible = False
      Case CA_TAB_RV_AND_BORROW_RECEIPT
         fraTab(CA_TAB_BORROW).Visible = False
         fraTab(CA_TAB_RV_AND_BORROW_RECEIPT).Visible = True
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SmartTab_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtApproveAmt_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtApproveAmt)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtApproveAmt_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBorrowAmt_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtBorrowAmt)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBorrowAmt_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBorrowDesc_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtBorrowDesc)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBorrowDesc_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBorrowPos_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtBorrowPos)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBorrowPos_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
'
'Private Sub txtDocNo_Change()
'On Error GoTo ErrHandle
'
'   If mMainMode = Ready Then
'      Call ClearData(True)
'      mMainMode = Initial
'      Call SetMode(Me, mMainMode)
'      Call SetLocalMode
'   End If
'
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_Change")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub
'
'Private Sub txtDocNo_GotFocus()
'On Error GoTo ErrHandle
'
'   Call SetHighLightTextBox(txtDocNo)
'
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_GotFocus")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub
'
'Private Sub txtDocNo_KeyPress(KeyAscii As Integer)
'On Error GoTo ErrHandle
'   If Not mLock.LockUI Then
'      Exit Sub
'   End If
'
'   If KeyAscii <> vbKeyReturn Then
'      GoTo BEFORE_EXIT
'   End If
'
'   If mMainMode <> Initial And mMainMode <> Ready Then
'      GoTo BEFORE_EXIT
'   End If
'
'   If Not CheckKeyPress_Permission(cmdSearch.tag, vbKeyReturn) Then
'      GoTo BEFORE_EXIT
'   End If
'
'   If Not AccValidate_Org_Ex(mskOrgCode, txtOrgName, lblOrg.Caption, True) Then
'      mLock.UnlockUI
'      If mskOrgCode.Enabled Then
'         mskOrgCode.SetFocus
'      End If
'      GoTo BEFORE_EXIT
'   End If
'
'   If Len(txtDocNo.Text) = 0 Then
'      MsgBox GetMsg(Missing_Data, lblDocNo.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
'      mLock.UnlockUI
'      If txtDocNo.Enabled Then
'         txtDocNo.SetFocus
'      End If
'      GoTo BEFORE_EXIT
'   End If
'
'   If Not GetBorrow Then
'      mLock.UnlockUI
'      If txtDocNo.Enabled Then
'         txtDocNo.SetFocus
'      End If
'      GoTo BEFORE_EXIT
'   End If
'
'   mMainMode = Ready
'   Call SetMode(Me, mMainMode)
'   Call SetLocalMode
'
'BEFORE_EXIT:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Exit Sub
'ErrHandle:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_KeyPress")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub

Private Sub txtDueDate_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtDueDate)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDueDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRcpAmt_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtRcpAmt)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRcpAmt_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRcpNo_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtRcpNo)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRcpNo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRefDocDate_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtRefDocDate)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRefDocDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRvAmt_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtRvAmt)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRvAmt_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRvNo_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtRvNo)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRvNo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


'###############################################
'##                                         Sub & Function                                            ##
'###############################################

Private Sub InitialGrid()
On Error GoTo ErrHandle
   
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, True, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 7, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่", 13, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชดใช้เป็นใบสำคัญ", 20, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบรับสำคัญ", 20, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชดใช้เป็นเงินสด/เช็ค", 20, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบเสร็จรับเงิน", 20, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เช็ค", 20, jgexAlignCenter)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "FLAG_RCP", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "REF_DOC_ID", 0, jgexAlignCenter, , , False)

   m_TotalWidth = 100

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.Init(GCOL.C_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialGrid")
   Err.Raise gErrhandler.LastErrNo, "InitialGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SetControlProperty()
On Error GoTo ErrHandle
   
   Dim i As Integer
   
   Call ResetControlProperty(Me)
   
   For i = 0 To cmdDate.count - 1
      cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
   Next i
   
   cboBorrowName.Clone = gCboOfficer
   cboBorrowName.LockLevel = cbsOffice
   
   'mskDocNo.MaxLength = 20
   
   txtBorrowPos.maxLength = 100
   txtBorrowDesc.maxLength = 250
   
   txtBorrowAmt.InputStyle = eCurrency
   txtApproveAmt.InputStyle = eCurrency
   
   txtBorrowAmt.MaxValue = 9999999999999.99
   txtApproveAmt.MaxValue = 9999999999999.99
   
   txtRvAmt.alignment = vbRightJustify
   txtRcpAmt.alignment = vbRightJustify
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetControlProperty")
   Err.Raise gErrhandler.LastErrNo, "SetControlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle

   Dim Index As Integer

   Index = 0
   mskOrgCode.tabIndex = Index
   Index = Index + 1
   cmdOrg.tabIndex = Index
   Index = Index + 1
   txtOrgName.tabIndex = Index
   Index = Index + 1
   chkCompleteFlag.tabIndex = Index
   Index = Index + 1
   mskDocNo.tabIndex = Index
   Index = Index + 1
   cmdDocNo.tabIndex = Index
   Index = Index + 1
   mskDate(CA_DOC_DATE).tabIndex = Index
   Index = Index + 1
   cmdDate(CA_DOC_DATE).tabIndex = Index
   Index = Index + 1
   cboBorrowName.tabIndex = Index
   Index = Index + 1
   txtBorrowPos.tabIndex = Index
   Index = Index + 1
   mskCardID.tabIndex = Index
   Index = Index + 1
   optBorrowType(0).tabIndex = Index
   Index = Index + 1
   optBorrowType(1).tabIndex = Index
   Index = Index + 1
   mskDate(CA_ARRIVE_DATE).tabIndex = Index
   Index = Index + 1
   cmdDate(CA_ARRIVE_DATE).tabIndex = Index
   Index = Index + 1
   txtBorrowDesc.tabIndex = Index
   Index = Index + 1
   txtBorrowAmt.tabIndex = Index
   Index = Index + 1
   txtApproveAmt.tabIndex = Index
   Index = Index + 1
   txtDueDate.tabIndex = Index
   Index = Index + 1
   cboBorrowReceiveType.tabIndex = Index
   Index = Index + 1
   cboBank.tabIndex = Index
   Index = Index + 1
   mskBookNo.tabIndex = Index
   Index = Index + 1
   SmartTab.tabIndex = Index
   Index = Index + 1
   chkBorrow.tabIndex = Index
   Index = Index + 1
   mskDate(CA_RECEIVE_DATE).tabIndex = Index
   Index = Index + 1
   cmdDate(CA_RECEIVE_DATE).tabIndex = Index
   Index = Index + 1
   mskDate(CA_DUE_DATE).tabIndex = Index
   Index = Index + 1
   cmdDate(CA_DUE_DATE).tabIndex = Index
   Index = Index + 1
   grdData.tabIndex = Index
   Index = Index + 1
   txtRefDocDate.tabIndex = Index
   Index = Index + 1
   txtRvAmt.tabIndex = Index
   Index = Index + 1
   txtRvNo.tabIndex = Index
   Index = Index + 1
   txtRcpAmt.tabIndex = Index
   Index = Index + 1
   txtRcpNo.tabIndex = Index
   Index = Index + 1
   cmdAdd.tabIndex = Index
   Index = Index + 1
   cmdEdit.tabIndex = Index
   Index = Index + 1
   cmdDelete.tabIndex = Index
   Index = Index + 1
   cmdSearch.tabIndex = Index
   Index = Index + 1
   cmdBorrow.tabIndex = Index
   Index = Index + 1
   cmdAddRv.tabIndex = Index
   Index = Index + 1
   cmdSearchBorrow.tabIndex = Index
   Index = Index + 1
   cmdSave.tabIndex = Index
   Index = Index + 1
   cmdCancel.tabIndex = Index
   Index = Index + 1
   cmdExit.tabIndex = Index
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub InitialData()
On Error GoTo ErrHandle
   
   Me.tag = SCREEN_ID
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdDocNo.tag = "SEARCH"
   cmdBorrow.tag = "SAVE_RECEIVE"
   cmdAddRv.tag = "DO_RV"
   cmdSearchBorrow.tag = "SEARCH_BORROW"
   Call InitForm_Style(Me)
   
   SmartTab.AddMenu TAB_BORROW_NAME
   SmartTab.AddMenu TAB_RV_AND_BORROW_RECEIPT_NAME
   SmartTab.ShowMenu
   SmartTab.Selected(CA_TAB_BORROW) = True
   
   If gUser.ORG_CENTER = "Y" Then
      mskDocNo.Text = "บย." & gUser.Org_Code & "/____/___"
      mskDocNo.Mask = "บย." & gUser.Org_Code & "/####/###"
   Else
      mskDocNo.Text = "บย." & gUser.Org_Code & "/____/___"
      mskDocNo.Mask = "บย." & gUser.Org_Code & "/####/###"
   End If

   cboBorrowReceiveType.Clear
   cboBorrowReceiveType.AddItem ""
   cboBorrowReceiveType.AddItem "เงินสด"
   cboBorrowReceiveType.AddItem "โอนเงิน"
   cboBorrowReceiveType.listindex = -1

   Call LoadCboBank(cboBank, mArrayBank, False)

   lblStatus.Caption = ""
   
   mMainMode = Initial
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
   SendKeys "{TAB}"
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialData")
   Err.Raise gErrhandler.LastErrNo, "InitialData", gErrhandler.LastErrMsg
End Sub

Private Sub ClearData(Optional pClearOption As Boolean = False)
On Error GoTo ErrHandle
   
   Dim obj As control
   
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         If pClearOption Then
            If obj.name = txtOrgName.name Then
               'Do Nothing
            Else
               obj.Text = ""
               obj.tag = ""
            End If
         Else
            obj.Text = ""
            obj.tag = ""
         End If
      ElseIf TypeOf obj Is MaskEdBox Then
         If pClearOption Then
            If obj.name = mskDocNo.name Or obj.name = mskOrgCode.name Then
               'Do Nothing
            Else
               obj.Text = ClearMskEd(obj)
               obj.tag = ""
            End If
'            If obj.name = mskDocNo.name And gUser.ORG_CENTER = "Y" Then
'               mskDocNo.Text = "บย." & gUser.Org_Code & "/____/___"
'            End If
         Else
            obj.Text = ClearMskEd(obj)
            obj.tag = ""
'            If obj.name = mskDocNo.name And gUser.ORG_CENTER = "Y" Then
'               mskDocNo.Text = "บย." & gUser.Org_Code & "/____/___"
'            End If
         End If
      ElseIf TypeOf obj Is CheckBox Then
         obj.value = CHK_FALSE
      ElseIf TypeOf obj Is ComboSelect Then
         obj.listindex = -1
         obj.Text = ""
      ElseIf TypeOf obj Is ComboBox Then
         obj.listindex = -1
      End If
   Next
   
   mCArray.Clear
   mCGridEX.Rebind
   SmartTab.Selected(CA_TAB_BORROW) = True
   mReceiveDate = ""
   
   lblStatus.Caption = ""
   
   If mMainMode = Ready Then
      mBorrowID = ""
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearData")
   Err.Raise gErrhandler.LastErrNo, "ClearData", gErrhandler.LastErrMsg
End Sub

Private Sub SearchClick()
On Error GoTo ErrHandle
   
   Dim frmSearch As frmACCS304s
   
   Set frmSearch = New frmACCS304s
   frmSearch.Show vbModal
   
   If Not frmSearch.P_SELECTED Then
      GoTo BEFORE_EXIT
   End If
   
   mskOrgCode.Text = Format_Org(frmSearch.P_ORG_FULLCODE)
   txtOrgName.Text = frmSearch.P_ORG_NAME
   mskOrgCode.tag = frmSearch.P_ORG_ID
   mskDocNo.Text = frmSearch.P_DOC_NO
   
   If Not GetBorrow Then
      GoTo BEFORE_EXIT
   End If
   
   mMainMode = Ready
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
BEFORE_EXIT:
   If Not frmSearch Is Nothing Then Set frmSearch = Nothing
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SearchClick")
   Err.Raise gErrhandler.LastErrNo, "SearchClick", gErrhandler.LastErrMsg
End Sub

Private Function DecodeStatus(value As String) As String
On Error GoTo ErrHandle
   
   Select Case value
      Case STATUS_NORMAL
         DecodeStatus = STATUS_NORMAL_DESC
      Case STATUS_CANCEL
         DecodeStatus = STATUS_CANCEL_DESC
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeStatus")
   Err.Raise gErrhandler.LastErrNo, "DecodeStatus", gErrhandler.LastErrMsg
End Function

Private Sub SetLocalMode()
On Error GoTo ErrHandle
   
   Dim obj As control
   
   Select Case mMainMode
      Case Initial
         For Each obj In Me
            If Not TypeOf obj Is Label And Not TypeOf obj Is Frame Then
               If TypeOf obj Is SmartTextBox Then
                  obj.Enabled = False
                  obj.TabStop = False
               Else
                  obj.Enabled = False
               End If
            End If

            If obj.name = "cmdAdd" Or obj.name = "cmdEdit" Or obj.name = "cmdDelete" _
            Or obj.name = "cmdSearch" Or obj.name = "cmdPrint" Or obj.name = "cmdExit" _
            Or obj.name = "SmartTab" Or obj.name = "cmdDocNo" Then
                  obj.Enabled = cBoolTag(obj.tag)
            End If
         Next

         Call SetOptionBorrowReceiveType(False)

         If gUser.ORG_CENTER = gOrgCenter.Org_Center_Y_Code Then
            mskOrgCode.Enabled = True
            cmdOrg.Enabled = True
         Else
            mskOrgCode.Enabled = False
            cmdOrg.Enabled = False
         End If

         mskOrgCode.Text = Format_Org(gUser.ORG_FULLCODE)
         txtOrgName.Text = gUser.ORG_NAME
         mskOrgCode.tag = gUser.ORG_ID

         mskDocNo.Enabled = True
         mskDocNo.TabStop = True
         SmartTab.Enabled = False
         cmdBorrow.Visible = False
         cmdAddRv.Visible = False
         cmdSearchBorrow.Visible = False

         lblOrg.ForeColor = CONST_TEXT_BLUE
         lblDocNo.ForeColor = CONST_TEXT_RED
         lblDate(CA_DOC_DATE).ForeColor = CONST_TEXT_BLACK
         lblBorrowName.ForeColor = CONST_TEXT_BLACK
         lblBorrowPos.ForeColor = CONST_TEXT_BLACK
         lblCardID.ForeColor = CONST_TEXT_BLACK
         lblBorrowAmt.ForeColor = CONST_TEXT_BLACK
         lblApproveAmt.ForeColor = CONST_TEXT_BLACK
         lblDate(CA_RECEIVE_DATE).ForeColor = CONST_TEXT_BLACK
         lblDate(CA_DUE_DATE).ForeColor = CONST_TEXT_BLACK

         cmdDetailAccount.Visible = False
         cmdDetailAccount.Enabled = False

      Case Ready
         For Each obj In Me
            If Not TypeOf obj Is Label And Not TypeOf obj Is Frame Then
               If TypeOf obj Is SmartTextBox Then
                  obj.Enabled = False
                  obj.TabStop = False
               Else
                  obj.Enabled = False
               End If
            End If

            If obj.name = "cmdAdd" Or obj.name = "cmdEdit" Or obj.name = "cmdDelete" _
            Or obj.name = "cmdSearch" Or obj.name = "cmdPrint" Or obj.name = "cmdExit" _
            Or obj.name = "SmartTab" Or obj.name = "cmdDocNo" Then
                  obj.Enabled = cBoolTag(obj.tag)
            End If
         Next

         If chkBorrow.value Then
            cmdDetailAccount.Visible = True
            cmdDetailAccount.Enabled = True
         End If

         If mCArray.ItemCount <> 0 Then
            grdData.Enabled = True
         End If

         If gUser.ORG_ID <> mskOrgCode.tag Then
            cmdEdit.Enabled = False
            cmdDelete.Enabled = False
            cmdBorrow.Enabled = False
            cmdAddRv.Enabled = False
            cmdSearch.Enabled = False
         Else
            If gUser.ORG_CENTER = gOrgCenter.Org_Center_Y_Code Then
               mskOrgCode.Enabled = True
               cmdOrg.Enabled = True
            Else
               mskOrgCode.Enabled = False
               cmdOrg.Enabled = False
            End If

            mskDocNo.Enabled = True
            Select Case mStatus
               Case STATUS_NORMAL
                  If mCArray.ItemCount <> 0 Then
                     cmdBorrow.Visible = False
                     cmdBorrow.Enabled = False
                     cmdAddRv.Visible = True
                     cmdAddRv.Enabled = cBoolTag(cmdAddRv.tag) And (chkCompleteFlag.value = CHK_FALSE)
                     SmartTab.Enabled = True
                  ElseIf mskDate(CA_RECEIVE_DATE).Text <> gConstMskDate And mskDate(CA_DUE_DATE).Text <> gConstMskDate Then
                     cmdBorrow.Visible = True
                     cmdBorrow.Enabled = cBoolTag(cmdBorrow.tag)
                     cmdAddRv.Visible = True
                     cmdAddRv.Enabled = cBoolTag(cmdAddRv.tag) And (chkCompleteFlag.value = CHK_FALSE)
                     SmartTab.Enabled = True
                  Else
                     cmdBorrow.Visible = True
                     cmdBorrow.Enabled = cBoolTag(cmdBorrow.tag)
                     cmdAddRv.Visible = False
                     cmdAddRv.Enabled = False
                     SmartTab.Enabled = False
                  End If
                  cmdSearchBorrow.Visible = True
                  cmdSearchBorrow.Enabled = cBoolTag(cmdSearchBorrow.tag)
                  
               Case STATUS_CANCEL
                  cmdEdit.Enabled = False
                  cmdDelete.Enabled = False
                  cmdBorrow.Visible = False
                  cmdBorrow.Enabled = False
                  cmdAddRv.Visible = False
                  cmdAddRv.Enabled = False
                  cmdSearchBorrow.Visible = False
                  cmdSearchBorrow.Enabled = False
                  
                  If mCArray.ItemCount <> 0 Or (mskDate(CA_RECEIVE_DATE).Text <> gConstMskDate And mskDate(CA_DUE_DATE).Text <> gConstMskDate) Then
                     SmartTab.Enabled = True
                  Else
                     SmartTab.Enabled = False
                  End If
                  
            End Select

            lblOrg.ForeColor = CONST_TEXT_BLUE
            lblDocNo.ForeColor = CONST_TEXT_RED
            lblDate(CA_DOC_DATE).ForeColor = CONST_TEXT_BLACK
            lblBorrowName.ForeColor = CONST_TEXT_BLACK
            lblBorrowPos.ForeColor = CONST_TEXT_BLACK
            lblCardID.ForeColor = CONST_TEXT_BLACK
            lblBorrowAmt.ForeColor = CONST_TEXT_BLACK
            lblApproveAmt.ForeColor = CONST_TEXT_BLACK
            lblDate(CA_RECEIVE_DATE).ForeColor = CONST_TEXT_BLACK
            lblDate(CA_DUE_DATE).ForeColor = CONST_TEXT_BLACK
         End If
         
      Case Add
         mskOrgCode.Enabled = False
         cmdOrg.Enabled = False

         mskOrgCode.Text = Format_Org(gUser.ORG_FULLCODE)
         txtOrgName.Text = gUser.ORG_NAME
         mskOrgCode.tag = gUser.ORG_ID

         cmdDocNo.Enabled = False
         mskDate(CA_DOC_DATE).Enabled = True
         cmdDate(CA_DOC_DATE).Enabled = True
         cboBorrowName.Enabled = True
         txtBorrowPos.Enabled = True
         mskCardID.Enabled = True
         txtBorrowDesc.Enabled = True
         txtBorrowDesc.TabStop = True
         txtBorrowAmt.Enabled = True
         txtBorrowAmt.TabStop = True
         txtApproveAmt.Enabled = True
         txtApproveAmt.TabStop = True
         Call SetOptionBorrowType(True, 0)
         cboBorrowReceiveType.Enabled = True

         lblOrg.ForeColor = CONST_TEXT_BLUE
         lblDocNo.ForeColor = CONST_TEXT_RED
         lblDate(CA_DOC_DATE).ForeColor = CONST_TEXT_BLUE
         lblBorrowName.ForeColor = CONST_TEXT_BLUE
         lblBorrowPos.ForeColor = CONST_TEXT_BLUE
         lblCardID.ForeColor = CONST_TEXT_BLUE
         lblBorrowAmt.ForeColor = CONST_TEXT_BLUE
         lblApproveAmt.ForeColor = CONST_TEXT_BLUE
         
         mLock.UnlockUI
         If mskDocNo.Enabled And mskDocNo.Visible Then
            mskDocNo.SetFocus
         End If
         
      Case edit
         Select Case mEditMode
            'จัดทำเงินยืมทดรองจ่ายแล้ว
            Case SVO_HEADER, SVO_COMPLETE_FLAG
               If mskDate(CA_RECEIVE_DATE).Text <> gConstMskDate And mskDate(CA_DUE_DATE).Text <> gConstMskDate Then
                  SmartTab.Selected(CA_TAB_BORROW) = True
                  SmartTab.Enabled = False

                  mskOrgCode.Enabled = False
                  cmdOrg.Enabled = False
                  chkCompleteFlag.Enabled = True
                  mskDocNo.Enabled = False
                  mskDocNo.TabStop = False
                  cmdDocNo.Enabled = False
                  mskDate(CA_DOC_DATE).Enabled = False
                  cmdDate(CA_DOC_DATE).Enabled = False
                  cboBorrowName.Enabled = False
                  txtBorrowPos.Enabled = False
                  mskCardID.Enabled = False
                  txtBorrowDesc.Enabled = True
                  txtBorrowDesc.TabStop = True
                  txtBorrowAmt.Enabled = False
                  txtBorrowAmt.TabStop = False
                  txtApproveAmt.Enabled = False
                  txtApproveAmt.TabStop = False
                  Call SetOptionBorrowType(False, -1)
                  cboBorrowReceiveType.Enabled = False

                  lblOrg.ForeColor = CONST_TEXT_BLACK
                  lblDocNo.ForeColor = CONST_TEXT_BLACK
                  lblDate(CA_DOC_DATE).ForeColor = CONST_TEXT_BLACK
                  lblBorrowName.ForeColor = CONST_TEXT_BLACK
                  lblBorrowPos.ForeColor = CONST_TEXT_BLACK
                  lblCardID.ForeColor = CONST_TEXT_BLACK
                  lblBorrowAmt.ForeColor = CONST_TEXT_BLACK
                  lblApproveAmt.ForeColor = CONST_TEXT_BLACK
                  
                  mLock.UnlockUI
                  If chkCompleteFlag.Enabled And chkCompleteFlag.Visible Then
                     chkCompleteFlag.SetFocus
                  End If
                  
               Else
                  SmartTab.Selected(CA_TAB_BORROW) = True
                  SmartTab.Enabled = False
                  
                  mskOrgCode.Enabled = False
                  cmdOrg.Enabled = False
                  chkCompleteFlag.Enabled = False
                  mskDocNo.Enabled = True
                  mskDocNo.TabStop = True
                  cmdDocNo.Enabled = False
                  mskDate(CA_DOC_DATE).Enabled = True
                  cmdDate(CA_DOC_DATE).Enabled = True
                  cboBorrowName.Enabled = True
                  txtBorrowPos.Enabled = True
                  mskCardID.Enabled = True
                  txtBorrowDesc.Enabled = True
                  txtBorrowDesc.TabStop = True
                  txtBorrowAmt.Enabled = True
                  txtBorrowAmt.TabStop = True
                  txtApproveAmt.Enabled = True
                  txtApproveAmt.TabStop = True
                  Call SetOptionBorrowType(True, -1)
                  If optBorrowType(1).value And optBorrowType(1).Enabled Then
                     mskDate(CA_ARRIVE_DATE).Enabled = True
                     cmdDate(CA_ARRIVE_DATE).Enabled = True
                  End If

                  cboBorrowReceiveType.Enabled = True
                  If cboBorrowReceiveType.Enabled = True And cboBorrowReceiveType.listindex = IDX_BORROW_RECEIVE_TYPE_TF Then
                     cboBank.Enabled = True

                     lblBank.ForeColor = CONST_TEXT_BLUE
                     lblBookNo.ForeColor = CONST_TEXT_BLUE
                  Else
                     cboBank.Enabled = False
                     mskBookNo.Enabled = False
                     cboBank.listindex = -1
                     mskBookNo.Mask = ""
                     mskBookNo.Text = ""

                     lblBank.ForeColor = CONST_TEXT_BLACK
                     lblBookNo.ForeColor = CONST_TEXT_BLACK
                  End If

                  lblOrg.ForeColor = CONST_TEXT_BLUE
                  lblDocNo.ForeColor = CONST_TEXT_RED
                  lblDate(CA_DOC_DATE).ForeColor = CONST_TEXT_BLUE
                  lblBorrowName.ForeColor = CONST_TEXT_BLUE
                  lblBorrowPos.ForeColor = CONST_TEXT_BLUE
                  lblCardID.ForeColor = CONST_TEXT_BLUE
                  lblBorrowAmt.ForeColor = CONST_TEXT_BLUE
                  lblApproveAmt.ForeColor = CONST_TEXT_BLUE
                  
                  mLock.UnlockUI
                  If mskDocNo.Enabled And mskDocNo.Visible Then
                     mskDocNo.SetFocus
                  End If
                  
               End If

               cmdDetailAccount.Visible = False
               cmdDetailAccount.Enabled = False
               cmdBorrow.Visible = False
               cmdAddRv.Visible = False
               cmdSearchBorrow.Visible = False
               
            'บันทึกรับเงินยืมแล้ว
            Case SVO_DETAIL_BORROW
               SmartTab.Selected(CA_TAB_BORROW) = True
               SmartTab.Enabled = False
               
               mskOrgCode.Enabled = False
               cmdOrg.Enabled = False
               mskDocNo.Enabled = False
               mskDocNo.TabStop = False
               cmdDocNo.Enabled = False
               
               chkBorrow.Enabled = True
               Call chkBorrow_Click

               cmdDetailAccount.Visible = False
               cmdDetailAccount.Enabled = False
               cmdEdit.Visible = False
               cmdBorrow.Visible = True
               cmdBorrow.Enabled = False
               cmdAddRv.Visible = False
               cmdSearchBorrow.Visible = False
               
               Call SetOptionBorrowType(False, -1)

               mLock.UnlockUI
               SmartTab.Selected(CA_TAB_BORROW) = True
               If chkBorrow.Enabled And chkBorrow.Visible Then
                  chkBorrow.SetFocus
               End If
               
            'บันทึกเงินคืนครบแล้ว
'            Case SVO_COMPLETE_FLAG
'               SmartTab.Selected(CA_TAB_RV_AND_BORROW_RECEIPT) = True
'               SmartTab.Enabled = False
'
'               cmdBorrow.Visible = False
'               cmdAddRv.Visible = False
'               cmdSearchBorrow.Visible = False
               
         End Select
         
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub SetOptionBorrowType(ByVal pEnable As Boolean, pSelected As Integer)
   optBorrowType(0).Enabled = pEnable
   optBorrowType(1).Enabled = pEnable
   If pSelected > -1 Then
      optBorrowType(pSelected).value = True
   End If
'   If pEnable And optBorrowType(1).Enabled Then
'      lblArriveDate.ForeColor = CONST_TEXT_BLUE
'      mskDate(3).Enabled = True
'      cmdDate(3).Enabled = True
'   End If
End Sub

Private Sub SetOptionBorrowReceiveType(ByVal pEnable As Boolean)
   If cboBorrowReceiveType.listindex = IDX_BORROW_RECEIVE_TYPE_TF Then
      lblBank.ForeColor = CONST_TEXT_BLUE
      lblBookNo.ForeColor = CONST_TEXT_BLUE
      cboBank.Enabled = pEnable
      mskBookNo.Enabled = pEnable
   Else
      lblBank.ForeColor = CONST_TEXT_BLACK
      lblBookNo.ForeColor = CONST_TEXT_BLACK
      cboBank.Enabled = False
      mskBookNo.Enabled = False

      cboBank.listindex = -1
      mskBookNo.Mask = ""
      mskBookNo.Text = ""
   End If
End Sub

Private Function LookUpAccJournal() As Boolean
On Error GoTo ErrHandle
   
   LookUpAccJournal = False
   
   Dim i As Integer
   Dim strBudgetYear As String
   Dim strOrgID As String
   Dim strJournalDate As String
   Dim strJournalDesc As String
   Dim strEfType As String
   Dim strJrFlag As String
   Dim strJrAmt As String
   Dim strAccID As String
   Dim strTmpEfType As String
   
   If Not ListBorrowForJournal Then
      GoTo BEFORE_EXIT
   End If
   
   Set mClsJournal = New clsAccJournal
   Call mClsJournal.Initialize
   
   For i = 1 To mCArrayJournal.ItemCount
      strBudgetYear = mCArrayJournal(i, GCOL_JR.C_JR_BUDGET_YEAR)
      strOrgID = mskOrgCode.tag
      strJournalDate = DateDMY2YMD(mskDate(CA_RECEIVE_DATE).Text)
      strJournalDesc = mCArrayJournal(i, GCOL_JR.C_JR_JOURNAL_DESC)
      strEfType = mCArrayJournal(i, GCOL_JR.C_JR_EF_TYPE)
      strJrFlag = mCArrayJournal(i, GCOL_JR.C_JR_JR_FLAG)
      strJrAmt = mCArrayJournal(i, GCOL_JR.C_JR_JR_AMT)
      strAccID = mCArrayJournal(i, GCOL_JR.C_JR_ACC_ID)
      
      If strEfType <> strTmpEfType Then
         Call mClsJournal.AddHeader(strBudgetYear, strOrgID, strJournalDate, strJournalDesc, strEfType)
      End If
      
      Call mClsJournal.AddJrDetail(strJrFlag, strJrAmt, strAccID, "", "", "")
      strTmpEfType = strEfType
   Next i
   
   If Not mClsJournal.ShowLookUpAccJR Then
      GoTo BEFORE_EXIT
   End If
   
   LookUpAccJournal = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LookUpAccJournal")
   Err.Raise gErrhandler.LastErrNo, "LookUpAccJournal", gErrhandler.LastErrMsg
End Function

Private Function ValidateHeader() As Boolean
On Error GoTo ErrHandle
   
   ValidateHeader = False
   
   If Not AccValidate_Org_Ex(mskOrgCode, txtOrgName, lblOrg.Caption, True) Then
      mLock.UnlockUI
      If mskOrgCode.Enabled Then
         mskOrgCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(Replace$(mskDocNo.Text, "_", ""))) <> Len(gConstBorrowDocNoFormat) Then
      MsgBox GetMsg(Missing_Data, lblDocNo.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If mskDocNo.Enabled Then
         mskDocNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date(mskDate(CA_DOC_DATE).Text, lblDate(CA_DOC_DATE).Caption, True, True) Then
      mLock.UnlockUI
      If mskDate(CA_DOC_DATE).Enabled Then
         mskDate(CA_DOC_DATE).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(cboBorrowName.Text, lblBorrowName.Caption, 1, 100, True) Then
      mLock.UnlockUI
      If cboBorrowName.Enabled Then
         cboBorrowName.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtBorrowPos.Text, lblBorrowPos.Caption, 1, 100, True) Then
      mLock.UnlockUI
      If txtBorrowPos.Enabled Then
         txtBorrowPos.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_CardID(mskCardID.Text, lblCardID.Caption, True) Then
      mLock.UnlockUI
      If mskCardID.Enabled Then
         mskCardID.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If optBorrowType(1).value = True Then
      If Not AccValidate_Date(mskDate(CA_ARRIVE_DATE).Text, lblArriveDate.Caption, True) Then
         mLock.UnlockUI
         If mskDate(CA_ARRIVE_DATE).Enabled Then
            mskDate(CA_ARRIVE_DATE).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not AccValidate_Number(txtBorrowAmt.Text, lblBorrowAmt.Caption, True, True) Then
      mLock.UnlockUI
      If txtBorrowAmt.Enabled And txtBorrowAmt.Visible Then
         txtBorrowAmt.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Number(txtApproveAmt.Text, lblApproveAmt.Caption, True, True) Then
      mLock.UnlockUI
      If txtApproveAmt.Enabled And txtApproveAmt.Visible Then
         txtApproveAmt.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   Dim clsV As clsValidateCboOfficer
   Set clsV = New clsValidateCboOfficer
   Call clsV.AddCombo(cboBorrowName)
   If Not clsV.Validate Then
      GoTo BEFORE_EXIT
   End If

   If cboBorrowReceiveType.listindex <= 0 Then
      MsgBox GetMsg(Require_Data_Combo, lblBorrowReceiveType), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If cboBorrowReceiveType.Enabled And cboBorrowReceiveType.Visible Then cboBorrowReceiveType.SetFocus
      GoTo BEFORE_EXIT
   End If

   If cboBorrowReceiveType.listindex = IDX_BORROW_RECEIVE_TYPE_TF Then
      If cboBank.listindex < 0 Then
         MsgBox GetMsg(Require_Data_Combo, lblBank), vbExclamation, MSG_TITLE_EXCLAMATION
         mLock.UnlockUI
         If cboBank.Enabled And cboBank.Visible Then cboBank.SetFocus
         GoTo BEFORE_EXIT
      End If

      If Unformat_BookBankNo(mskBookNo.Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblBookNo.Caption, "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If mskBookNo.Visible And mskBookNo.Enabled Then mskBookNo.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

   If CDbl(txtBorrowAmt.Text) < CDbl(txtApproveAmt.Text) Then
      MsgBox GetMsg(Invalid_Data, "จำนวนเงิน", " จำนวนเงินที่อนุมัติต้องไม่มากกว่าจำนวนเงินขอยืม"), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtBorrowAmt.Enabled And txtBorrowAmt.Visible Then
         txtBorrowAmt.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   ValidateHeader = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateHeader")
   Err.Raise gErrhandler.LastErrNo, "ValidateHeader", gErrhandler.LastErrMsg
End Function

Private Function ValidateDetailBorrow() As Boolean
On Error GoTo ErrHandle
   
   ValidateDetailBorrow = False
   
   If chkBorrow.value = CHECKED Then
      If Not AccValidate_Date(mskDate(CA_RECEIVE_DATE).Text, lblDate(CA_RECEIVE_DATE).Caption, True, True) Then
         mLock.UnlockUI
         SmartTab.Selected(CA_TAB_BORROW) = True
         If mskDate(CA_RECEIVE_DATE).Enabled Then
            mskDate(CA_RECEIVE_DATE).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If Not AccValidate_Date_Compare(mskDate(CA_RECEIVE_DATE).Text, mskDate(CA_DOC_DATE).Text, lblDate(CA_RECEIVE_DATE).Caption, lblDate(CA_DOC_DATE).Caption, DATECMP_LESSER) Then
         mLock.UnlockUI
         SmartTab.Selected(CA_TAB_BORROW) = True
         If mskDate(CA_RECEIVE_DATE).Enabled Then
            mskDate(CA_RECEIVE_DATE).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If Not AccValidate_Date(mskDate(CA_DUE_DATE).Text, lblDate(CA_DUE_DATE).Caption, True, False) Then
         mLock.UnlockUI
         SmartTab.Selected(CA_TAB_BORROW) = True
         If mskDate(CA_DUE_DATE).Enabled Then
            mskDate(CA_DUE_DATE).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If Not AccValidate_Date_Compare(mskDate(CA_DUE_DATE).Text, mskDate(CA_RECEIVE_DATE).Text, lblDate(CA_DUE_DATE).Caption, lblDate(CA_RECEIVE_DATE).Caption, DATECMP_LESSER) Then
         mLock.UnlockUI
         SmartTab.Selected(CA_TAB_BORROW) = True
         If mskDate(CA_DUE_DATE).Enabled Then
            mskDate(CA_DUE_DATE).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   ElseIf chkBorrow.value = Unchecked Then
      If Len(mReceiveDate) = 0 Then
         MsgBox GetMsg(Reguire_OptionButton, "บันทึกรับเงินยืม"), vbExclamation, MSG_TITLE_EXCLAMATION
         mLock.UnlockUI
         If chkBorrow.Enabled And chkBorrow.Visible Then
            chkBorrow.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   ValidateDetailBorrow = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateDetailBorrow")
   Err.Raise gErrhandler.LastErrNo, "ValidateDetailBorrow", gErrhandler.LastErrMsg
End Function

Private Function GetBorrow() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Integer
   Dim lngRowCount As Long
   Dim lngColCount As Long
   Dim strData() As String
   Dim cls As clsPipeData
   Dim strTmp As String
   
   Dim strOrgID As String
   Dim strDocNo As String

   Dim strAccountStyle As String
   Dim strAccountFormat As String

   GetBorrow = False
   
   strServiceName = "A3_GetBorrow"
   
   mCArray.Clear
   mCGridEX.Rebind

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strOrgID = mskOrgCode.tag
   strDocNo = mskDocNo.Text
   
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", strOrgID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "DOC_NO", strDocNo) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg, True) Then
      GoTo BEFORE_EXIT
   End If
   
   mskOrgCode.Text = Format_Org(SASDGetValue(gSaSc, lngSout, "ORG_CODE"))
   txtOrgName.Text = SASDGetValue(gSaSc, lngSout, "ORG_NAME")
   mskOrgCode.tag = SASDGetValue(gSaSc, lngSout, "ORG_ID")
   mskDocNo.Text = SASDGetValue(gSaSc, lngSout, "DOC_NO")
   mTmpDocNo = mskDocNo.Text
   mBorrowID = SASDGetValue(gSaSc, lngSout, "BORROW_ID")
   mskDate(CA_DOC_DATE).Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "DOC_DATE"))
   cboBorrowName.Text = SASDGetValue(gSaSc, lngSout, "BORROW_NAME")
   txtBorrowPos.Text = SASDGetValue(gSaSc, lngSout, "BORROW_POS")
   strTmp = SASDGetValue(gSaSc, lngSout, "CARD_ID")
   mskCardID.Text = IIf(Len(strTmp) = 0, gConstCardIDFormat, Format_CardID(strTmp))
   txtBorrowDesc.Text = SASDGetValue(gSaSc, lngSout, "BORROW_DESC")
   txtBorrowAmt.Text = SASDGetValue(gSaSc, lngSout, "BORROW_AMT")
   txtApproveAmt.Text = SASDGetValue(gSaSc, lngSout, "APPROVE_AMT")
   txtDueDate.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "DUE_DATE"))
   
   mReceiveDate = SASDGetValue(gSaSc, lngSout, "RECEIVE_DATE")
   mskDate(CA_RECEIVE_DATE).Text = IIf(Len(mReceiveDate) = 0, gConstMskDate, ThaiDate(mReceiveDate))
   strTmp = SASDGetValue(gSaSc, lngSout, "DUE_DATE")
   mskDate(CA_DUE_DATE).Text = IIf(Len(strTmp) = 0, gConstMskDate, ThaiDate(strTmp))
   
   If mskDate(CA_RECEIVE_DATE).Text <> gConstMskDate And mskDate(CA_DUE_DATE).Text <> gConstMskDate Then
      chkBorrow.value = CHK_TRUE
   Else
      chkBorrow.value = CHK_FALSE
   End If
   
   mDocStatus = SASDGetValue(gSaSc, lngSout, "DOC_STATUS")
   strTmp = SASDGetValue(gSaSc, lngSout, "COMPLETE_FLAG")
   chkCompleteFlag.value = IIf(strTmp = FLAG_Y, CHK_TRUE, CHK_FALSE)
   mStatus = SASDGetValue(gSaSc, lngSout, "STATUS")
   lblStatus.Caption = "สถานะ - " & DecodeStatus(mStatus)
   
   If SASDGetValue(gSaSc, lngSout, "BORROW_TYPE") = "1" Then
      optBorrowType(0).value = True
      mskDate(CA_ARRIVE_DATE).Text = gConstMskDate
   Else
      optBorrowType(1).value = True
      mskDate(CA_ARRIVE_DATE).Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "ARRIVE_DATE"))
   End If

   strTmp = SASDGetValue(gSaSc, lngSout, "BORROW_RECEIVE_TYPE")
   If strTmp = BORROW_RECEIVE_TYPE_CS Then
      cboBorrowReceiveType.listindex = IDX_BORROW_RECEIVE_TYPE_CS
   ElseIf strTmp = BORROW_RECEIVE_TYPE_TF Then
      cboBorrowReceiveType.listindex = IDX_BORROW_RECEIVE_TYPE_TF
   Else
      cboBorrowReceiveType.listindex = -1
   End If

   strTmp = SASDGetValue(gSaSc, lngSout, "BANK_ID")
   If strTmp <> "" Then
      For i = 1 To mArrayBank.ItemCount
         If mArrayBank(i, COL_BANK.C_BANK_ID) = strTmp Then
            cboBank.listindex = i - 1
            Exit For
         End If
      Next i
   Else
      cboBank.listindex = -1
   End If

   If cboBank.listindex >= 0 Then
      cboBank.Text = SASDGetValue(gSaSc, lngSout, "BANK_NAME")
      strTmp = Unformat_BookBankNo(SASDGetValue(gSaSc, lngSout, "ACCOUNT_NO"))
      Call GetAccountFormat(cboBank, strAccountStyle, strAccountFormat)
      mskBookNo.Mask = strAccountFormat
      mskBookNo.Text = strAccountStyle
      mskBookNo.Text = Format_BookBankNo(strTmp)
   End If

   txtCreateUser.Text = SASDGetValue(gSaSc, lngSout, "CREATE_USER")
   txtCreateDatetime.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "CREATE_DATETIME"))
   txtUpdateUser.Text = SASDGetValue(gSaSc, lngSout, "UPDATE_USER")
   txtUpdateDatetime.Text = ThaiDate(SASDGetValue(gSaSc, lngSout, "UPDATE_DATETIME"))
   
   lngRowCount = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT"))
   lngColCount = val(SASDGetValue(gSaSc, lngSout, "COL_COUNT"))
   
   If lngRowCount <> 0 Then
      ReDim strData(GCOL.C_COUNT) As String
      Set cls = New clsPipeData
      
      With cls
         If Not .Init(gSaSc, columnpipe, lngRowCount, GCOL.C_COUNT, lngSout) Then
            GoTo BEFORE_EXIT
         End If
               
         Call .SetValue(GCOL.C_FLAG_RCP, "FLAG_RCP")
         Call .SetValue(GCOL.C_REF_DOC_ID, "REF_DOC_ID")
         Call .SetValue(GCOL.C_REF_DOC_DATE, "REF_DOC_DATE")
         Call .SetValue(GCOL.C_RV_AMT, "RV_AMT")
         Call .SetValue(GCOL.C_RV_NO, "RV_NO")
         Call .SetValue(GCOL.C_RCP_AMT, "RCP_AMT")
         Call .SetValue(GCOL.C_RCP_NO, "RCP_NO")
         Call .SetValue(GCOL.C_CHEQUE_NO, "CHEQUE_NO")
         
         For i = 1 To lngRowCount
            strData(GCOL.C_SEQUENCE) = i
            strData(GCOL.C_FLAG_RCP) = .GetValue(GCOL.C_FLAG_RCP)
            strData(GCOL.C_REF_DOC_ID) = .GetValue(GCOL.C_REF_DOC_ID)
            strData(GCOL.C_REF_DOC_DATE) = ThaiDate(.GetValue(GCOL.C_REF_DOC_DATE))
            strTmp = .GetValue(GCOL.C_RV_AMT)
            strData(GCOL.C_RV_AMT) = IIf(Len(strTmp) = 0, "", Format_Number(strTmp))
            strData(GCOL.C_RV_NO) = .GetValue(GCOL.C_RV_NO)
            strTmp = .GetValue(GCOL.C_RCP_AMT)
            strData(GCOL.C_RCP_AMT) = IIf(Len(strTmp) = 0, "", Format_Number(strTmp))
            strData(GCOL.C_RCP_NO) = .GetValue(GCOL.C_RCP_NO)
            strData(GCOL.C_CHEQUE_NO) = .GetValue(GCOL.C_CHEQUE_NO)
            
            If Not mCArray.Add(strData) Then
               GoTo BEFORE_EXIT
            End If
         Next i
      End With
      
      mCGridEX.Rebind
   
   End If
   
   GetBorrow = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetBorrow")
   Err.Raise gErrhandler.LastErrNo, "GetBorrow", gErrhandler.LastErrMsg
End Function

Private Function InsertBorrow(Optional ByVal pExOption As Boolean = False) As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim strOrgID As String
   Dim strDocNo As String
   Dim strDocDate As String
   Dim strChkBorrowName As String
   Dim strCardID As String
   Dim strBorrowName As String
   Dim strBorrowPos As String
   Dim strBorrowDesc As String
   Dim strBorrowAmt As String
   Dim strApproveAmt As String

   Dim strBorrowReceiveType As String
   Dim strBankID As String
   Dim strAccountNo As String

   InsertBorrow = False
   
   strServiceName = "A3_InsBorrow"

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strOrgID = mskOrgCode.tag
   strDocNo = Trim$(mskDocNo.Text)
   strDocDate = DateDMY2YMD(mskDate(CA_DOC_DATE).Text)
   strChkBorrowName = IIf(pExOption, CHK_BORROW_NAME_YES, CHK_BORROW_NAME_NO)
   strCardID = UnFormat_CardID(mskCardID.Text)
   strBorrowName = cboBorrowName.Text
   strBorrowPos = txtBorrowPos.Text
   strBorrowDesc = Trim$(txtBorrowDesc.Text)
   strBorrowAmt = IIf(Len(txtBorrowAmt.Text) = 0, "", Format_Number(txtBorrowAmt.Text, 2, False))
   strApproveAmt = IIf(Len(txtApproveAmt.Text) = 0, "", Format_Number(txtApproveAmt.Text, 2, False))

   If cboBorrowReceiveType.listindex = IDX_BORROW_RECEIVE_TYPE_CS Then
      strBorrowReceiveType = BORROW_RECEIVE_TYPE_CS
   ElseIf cboBorrowReceiveType.listindex = IDX_BORROW_RECEIVE_TYPE_TF Then
      strBorrowReceiveType = BORROW_RECEIVE_TYPE_TF
      strBankID = mArrayBank(cboBank.listindex + 1, COL_BANK.C_BANK_ID)
      strAccountNo = Unformat_BookBankNo(mskBookNo.Text)
   End If

   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", strOrgID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "DOC_NO", strDocNo) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "DOC_DATE", strDocDate) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "CHK_BORROW_NAME", strChkBorrowName) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "CARD_ID", strCardID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "BORROW_NAME", strBorrowName) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "BORROW_POS", strBorrowPos) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "BORROW_DESC", strBorrowDesc) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "BORROW_AMT", strBorrowAmt) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "APPROVE_AMT", strApproveAmt) Then
      GoTo BEFORE_EXIT
   End If
   If optBorrowType(0).value = True Then
      If Not SASDAddVar(gSaSc, lngSin, "BORROW_TYPE", "1") Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, lngSin, "ARRIVE_DATE", "") Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSaSc, lngSin, "BORROW_TYPE", "2") Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, lngSin, "ARRIVE_DATE", DateDMY2YMD(mskDate(CA_ARRIVE_DATE).Text)) Then GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSaSc, lngSin, "BORROW_RECEIVE_TYPE", strBorrowReceiveType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BANK_ID", strBankID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ACCOUNT_NO", strAccountNo) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   If SASDGetValue(gSaSc, lngSout, "EX_FLAG") = EX_FLAG Then
      If Not SASDShow_Return_Insert(gSaSc, lngSout, lngRetCode, strRetMsg, True, , True) Then
         GoTo BEFORE_EXIT
      End If
      mExFlag = True
   Else
      If Not SASDShow_Return_Insert(gSaSc, lngSout, lngRetCode, strRetMsg, True) Then
         If lngRetCode = RET_DUPLICATE_DATA Then
            If SASDGetValue(gSaSc, lngSout, "FIELD") = FIELD_DOC_NO Then
               mLock.UnlockUI
               If mskDocNo.Enabled And mskDocNo.Visible Then
                  mskDocNo.SetFocus
               End If
            End If
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   InsertBorrow = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "InsertBorrow")
   Err.Raise gErrhandler.LastErrNo, "InsertBorrow", gErrhandler.LastErrMsg
End Function

Private Function UpdateBorrow(Optional ByVal pExOption As Boolean = False) As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim strServiceOption As String
   Dim strBorrowID As String
   Dim strOrgID As String
   Dim strDocNo As String
   Dim strDocDate As String
   Dim strChkBorrowName As String
   Dim strCardID As String
   Dim strBorrowName As String
   Dim strBorrowPos As String
   Dim strBorrowDesc As String
   Dim strBorrowAmt As String
   Dim strApproveAmt As String
   Dim strReceiveDate As String
   Dim strDueDate As String
   Dim strCompleteFlag As String
   Dim strUserFullname As String
   Dim strBudgetYear As String

   Dim strBorrowReceiveType As String
   Dim strBankID As String
   Dim strAccountNo As String

   UpdateBorrow = False
   
   strServiceName = "A3_UpdBorrow"

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strServiceOption = mEditMode
   strBorrowID = mBorrowID
   strOrgID = mskOrgCode.tag
   strDocNo = Trim$(mskDocNo.Text)
   strDocDate = DateDMY2YMD(mskDate(CA_DOC_DATE).Text)
   strChkBorrowName = IIf(pExOption, CHK_BORROW_NAME_YES, CHK_BORROW_NAME_NO)
   strCardID = UnFormat_CardID(mskCardID.Text)
   strBorrowName = cboBorrowName.Text
   strBorrowPos = txtBorrowPos.Text
   strBorrowDesc = Trim$(txtBorrowDesc.Text)
   strBorrowAmt = IIf(Len(txtBorrowAmt.Text) = 0, "", Format_Number(txtBorrowAmt.Text, 2, False))
   strApproveAmt = IIf(Len(txtApproveAmt.Text) = 0, "", Format_Number(txtApproveAmt.Text, 2, False))

   If cboBorrowReceiveType.listindex = IDX_BORROW_RECEIVE_TYPE_CS Then
      strBorrowReceiveType = BORROW_RECEIVE_TYPE_CS
   ElseIf cboBorrowReceiveType.listindex = IDX_BORROW_RECEIVE_TYPE_TF Then
      strBorrowReceiveType = BORROW_RECEIVE_TYPE_TF
      strBankID = mArrayBank(cboBank.listindex + 1, COL_BANK.C_BANK_ID)
      strAccountNo = Unformat_BookBankNo(mskBookNo.Text)
   End If

   Select Case strServiceOption
      Case SVO_HEADER
         'Do Nothing
         
      Case SVO_DETAIL_BORROW
         If chkBorrow.value = CHK_FALSE Then
            strServiceOption = SVO_CANCEL_BORROW
         Else
            strReceiveDate = DateDMY2YMD(mskDate(CA_RECEIVE_DATE).Text)
            strDueDate = DateDMY2YMD(mskDate(CA_DUE_DATE).Text)
            strBudgetYear = GetBudgetYear(mskDate(CA_RECEIVE_DATE).Text)
         End If
         
         strUserFullname = gUser.FirstName & " " & gUser.LastName
         
         If chkBorrow.value = CHECKED Then
            If Not mClsJournal.AddVar_InsAcc(lngSin) Then
               GoTo BEFORE_EXIT
            End If
         End If
         
      Case SVO_COMPLETE_FLAG
         strCompleteFlag = IIf(chkCompleteFlag.value = CHK_TRUE, FLAG_Y, FLAG_N)
         
   End Select
   
   If Not SASDAddVar(gSaSc, lngSin, "SERVICE_OPTION", strServiceOption) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "BORROW_ID", strBorrowID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", strOrgID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "DOC_NO", strDocNo) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "DOC_DATE", strDocDate) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "CHK_BORROW_NAME", strChkBorrowName) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "CARD_ID", strCardID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "BORROW_NAME", strBorrowName) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "BORROW_POS", strBorrowPos) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "BORROW_DESC", strBorrowDesc) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "BORROW_AMT", strBorrowAmt) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "APPROVE_AMT", strApproveAmt) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "RECEIVE_DATE", strReceiveDate) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "DUE_DATE", strDueDate) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "COMPLETE_FLAG", strCompleteFlag) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "USER_FULLNAME", strUserFullname) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_YEAR", strBudgetYear) Then
      GoTo BEFORE_EXIT
   End If
   If optBorrowType(0).value = True Then
      If Not SASDAddVar(gSaSc, lngSin, "BORROW_TYPE", "1") Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, lngSin, "ARRIVE_DATE", "") Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSaSc, lngSin, "BORROW_TYPE", "2") Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, lngSin, "ARRIVE_DATE", DateDMY2YMD(mskDate(CA_ARRIVE_DATE).Text)) Then GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSaSc, lngSin, "BORROW_RECEIVE_TYPE", strBorrowReceiveType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BANK_ID", strBankID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ACCOUNT_NO", strAccountNo) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   If SASDGetValue(gSaSc, lngSout, "EX_FLAG") = EX_FLAG Then
      If Not SASDShow_Return_Update(gSaSc, lngSout, lngRetCode, strRetMsg, True, , True) Then
         GoTo BEFORE_EXIT
      End If
      mExFlag = True
   Else
      If Not SASDShow_Return_Update(gSaSc, lngSout, lngRetCode, strRetMsg, True) Then
         If lngRetCode = RET_DUPLICATE_DATA Then
            If SASDGetValue(gSaSc, lngSout, "FIELD") = FIELD_DOC_NO Then
               mLock.UnlockUI
               If mskDocNo.Enabled And mskDocNo.Visible Then
                  mskDocNo.SetFocus
               End If
            End If
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   UpdateBorrow = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateBorrow")
   Err.Raise gErrhandler.LastErrNo, "UpdateBorrow", gErrhandler.LastErrMsg
End Function

Private Function DeleteBorrow() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim strBorrowID As String
   Dim strOrgID As String
   
   DeleteBorrow = False
   
   strServiceName = "A3_DelBorrow"

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strBorrowID = mBorrowID
   strOrgID = mskOrgCode.tag
   
   If Not SASDAddVar(gSaSc, lngSin, "BORROW_ID", strBorrowID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", strOrgID) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_Delete(gSaSc, lngSout, lngRetCode, strRetMsg, True) Then
      GoTo BEFORE_EXIT
   End If
   
   DeleteBorrow = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteBorrow")
   Err.Raise gErrhandler.LastErrNo, "DeleteBorrow", gErrhandler.LastErrMsg
End Function

Private Function ListBorrowForJournal() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Integer
   Dim lngRowCount As Long
   Dim lngColCount As Long
   Dim strData() As String
   Dim cls As clsPipeData
   
   Dim strBorrowID As String
   Dim strReceiveDate As String
   
   ListBorrowForJournal = False
   
   strServiceName = "A3_LstBorrowForJournal"
   
   Set mCArrayJournal = New CgrdArray
   mCArrayJournal.Init (GCOL_JR.C_JR_COUNT)
   mCArrayJournal.Clear

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strBorrowID = mBorrowID
   strReceiveDate = DateDMY2YMD(mskDate(CA_RECEIVE_DATE).Text)
   
   If Not SASDAddVar(gSaSc, lngSin, "BORROW_ID", strBorrowID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "RECEIVE_DATE", strReceiveDate) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg, True) Then
      GoTo BEFORE_EXIT
   End If

   lngRowCount = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT"))
   lngColCount = val(SASDGetValue(gSaSc, lngSout, "COL_COUNT"))
   ReDim strData(GCOL_JR.C_JR_COUNT) As String
   Set cls = New clsPipeData
   
   With cls
      If Not .Init(gSaSc, columnpipe, lngRowCount, GCOL_JR.C_JR_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If
      
      Call .SetValue(GCOL_JR.C_JR_JOURNAL_DESC, "JOURNAL_DESC")
      Call .SetValue(GCOL_JR.C_JR_EF_TYPE, "EF_TYPE")
      Call .SetValue(GCOL_JR.C_JR_BUDGET_YEAR, "BUDGET_YEAR")
      Call .SetValue(GCOL_JR.C_JR_ACC_ID, "ACC_ID")
      Call .SetValue(GCOL_JR.C_JR_JR_FLAG, "JR_FLAG")
      Call .SetValue(GCOL_JR.C_JR_JR_AMT, "JR_AMT")
      
      For i = 1 To lngRowCount
         strData(GCOL_JR.C_JR_JOURNAL_DESC) = .GetValue(GCOL_JR.C_JR_JOURNAL_DESC)
         strData(GCOL_JR.C_JR_EF_TYPE) = .GetValue(GCOL_JR.C_JR_EF_TYPE)
         strData(GCOL_JR.C_JR_BUDGET_YEAR) = .GetValue(GCOL_JR.C_JR_BUDGET_YEAR)
         strData(GCOL_JR.C_JR_ACC_ID) = .GetValue(GCOL_JR.C_JR_ACC_ID)
         strData(GCOL_JR.C_JR_JR_FLAG) = .GetValue(GCOL_JR.C_JR_JR_FLAG)
         strData(GCOL_JR.C_JR_JR_AMT) = .GetValue(GCOL_JR.C_JR_JR_AMT)
         
         If Not mCArrayJournal.Add(strData) Then
            GoTo BEFORE_EXIT
         End If
      Next i
   End With
   
   ListBorrowForJournal = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ListBorrowForJournal")
   Err.Raise gErrhandler.LastErrNo, "ListBorrowForJournal", gErrhandler.LastErrMsg
End Function

Public Sub RefreshData()
On Error GoTo ErrHandle
   
   Call ClearData(True)
   
   If Not GetBorrow Then
      GoTo BEFORE_EXIT
   End If
   
   mMainMode = Ready
   Call SetMode(Me, mMainMode)
   Call SetLocalMode
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RefreshData")
   Err.Raise gErrhandler.LastErrNo, "RefreshData", gErrhandler.LastErrMsg
End Sub

Private Sub FillData()
On Error GoTo ErrHandle
   
   If grdData.Row <= 0 Then
      GoTo BEFORE_EXIT
   End If
   
   txtRefDocDate.Text = mCArray(grdData.Row, GCOL.C_REF_DOC_DATE)
   txtRvAmt.Text = mCArray(grdData.Row, GCOL.C_RV_AMT)
   txtRvNo.Text = mCArray(grdData.Row, GCOL.C_RV_NO)
   txtRcpAmt.Text = mCArray(grdData.Row, GCOL.C_RCP_AMT)
   txtRcpNo.Text = mCArray(grdData.Row, GCOL.C_RCP_NO)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData")
   Err.Raise gErrhandler.LastErrNo, "FillData", gErrhandler.LastErrMsg
End Sub

Public Function GetAccountFormat(cbo As ComboBox, ByRef accountStyle As String, ByRef accountFormat As String) As Integer
On Error GoTo ErrHandle
   Dim i As Long
   Dim iBookBankNoMaxUnit As Integer
   iBookBankNoMaxUnit = 0
   accountStyle = ""
   accountFormat = ""

   If cboBank.listindex < 0 Then GoTo BEFORE_EXIT
   If mArrayBank(cboBank.listindex + 1, COL_BANK.C_BOOK_BANK_NO_MAX_UNIT) <> "" Then
      iBookBankNoMaxUnit = CInt(mArrayBank(cboBank.listindex + 1, COL_BANK.C_BOOK_BANK_NO_MAX_UNIT))
   End If

   If iBookBankNoMaxUnit = 10 Then
      accountStyle = gConstAccount
      accountFormat = gConstAccountFormat
   ElseIf iBookBankNoMaxUnit = 12 Then
      accountStyle = gConstAccount_GSB
      accountFormat = gConstAccountFormat_GSB
   Else
      accountStyle = ""
      accountFormat = ""
   End If

   GetAccountFormat = iBookBankNoMaxUnit
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetAccountFormat")
   Err.Raise gErrhandler.LastErrNo, "GetListIndexByText", gErrhandler.LastErrMsg
End Function
