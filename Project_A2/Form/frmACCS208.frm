VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmACCS208 
   BackColor       =   &H80000014&
   BorderStyle     =   0  'None
   Caption         =   "ข้อมูล"
   ClientHeight    =   8370
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   12180
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   8370
   ScaleWidth      =   12180
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdCancelProcess 
      Caption         =   "ยกเลิกประมวลผล"
      Height          =   375
      Left            =   1230
      TabIndex        =   78
      Top             =   6705
      Width           =   1455
   End
   Begin VB.CommandButton cmdAdjust 
      Caption         =   "บันทึกปรับปรุงยอดการนำส่งเงิน"
      Height          =   375
      Left            =   4260
      TabIndex        =   75
      Top             =   6705
      Width           =   2535
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9330
      TabIndex        =   73
      Top             =   6705
      Width           =   1185
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   6840
      TabIndex        =   16
      Top             =   6705
      Width           =   1095
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไขชื่อผู้ลงนาม"
      Height          =   375
      Left            =   2730
      TabIndex        =   15
      Top             =   6705
      Width           =   1485
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   7980
      TabIndex        =   12
      Top             =   6705
      Width           =   1095
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6690
      Left            =   0
      TabIndex        =   2
      Top             =   -30
      Width           =   11715
      Begin VB.CheckBox ChkAll 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลือกทั้งหมด"
         Height          =   285
         Left            =   120
         TabIndex        =   17
         Top             =   180
         Width           =   1230
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   435
         Left            =   60
         TabIndex        =   3
         Top             =   6210
         Width           =   11535
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9480
            TabIndex        =   4
            TabStop         =   0   'False
            Top             =   90
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   16777215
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
            TabIndex        =   5
            TabStop         =   0   'False
            Top             =   90
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   16777215
            DisableForeColor=   0
            Enabled         =   0   'False
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "ADMIN"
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
         Begin EMS.SmartTextBox txtCreateDate 
            Height          =   315
            Left            =   3480
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   90
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
            Alignment       =   2
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   16777215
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
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   600
            TabIndex        =   7
            TabStop         =   0   'False
            Top             =   90
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   16777215
            DisableForeColor=   0
            Enabled         =   0   'False
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "ADMIN"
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
         Begin VB.Label lblCreateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   195
            Left            =   120
            TabIndex        =   11
            Top             =   90
            Width           =   435
         End
         Begin VB.Label lblCreateDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   195
            Left            =   2760
            TabIndex        =   10
            Top             =   90
            Width           =   645
         End
         Begin VB.Label lblUpdateDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   195
            Left            =   8595
            TabIndex        =   9
            Top             =   90
            Width           =   885
         End
         Begin VB.Label lblUpdateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   195
            Left            =   5640
            TabIndex        =   8
            Top             =   90
            Width           =   675
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   2340
         Left            =   120
         TabIndex        =   18
         Top             =   525
         Width           =   11475
         _ExtentX        =   20241
         _ExtentY        =   4128
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         MethodHoldFields=   -1  'True
         ForeColorInfoText=   255
         BackColorInfoText=   15649962
         GroupByBoxInfoText=   "ลากหัวคอลัมน์มาวางที่นี่ เพื่อจัดแสดงข้อมูลเป็นกลุ่ม"
         GroupByBoxVisible=   0   'False
         BackColorGBBox  =   15649962
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmACCS208.frx":0000
         FormatStyle(2)  =   "frmACCS208.frx":00E0
         FormatStyle(3)  =   "frmACCS208.frx":023C
         FormatStyle(4)  =   "frmACCS208.frx":02EC
         FormatStyle(5)  =   "frmACCS208.frx":03A0
         FormatStyle(6)  =   "frmACCS208.frx":0478
         ImageCount      =   0
         PrinterProperties=   "frmACCS208.frx":0530
      End
      Begin EMS_Control.SmartTab stbMainMenu 
         Height          =   450
         Left            =   90
         TabIndex        =   55
         Top             =   2940
         Width           =   11460
         _ExtentX        =   20214
         _ExtentY        =   794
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
      Begin VB.Frame FrameTab 
         BackColor       =   &H00FFFFC0&
         Height          =   2880
         Index           =   0
         Left            =   120
         TabIndex        =   13
         Top             =   3330
         Width           =   11445
         Begin VB.CommandButton cmdDetail 
            Caption         =   "รายละเอียดการลงบัญชี"
            Height          =   375
            Left            =   7080
            TabIndex        =   79
            Top             =   2400
            Width           =   2025
         End
         Begin EMS.SmartTextBox txtRentOrgName 
            Height          =   315
            Left            =   1380
            TabIndex        =   77
            TabStop         =   0   'False
            Top             =   2400
            Width           =   3945
            _ExtentX        =   6959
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
         Begin EMS.SmartTextBox txtDccDocDate 
            Height          =   315
            Left            =   4335
            TabIndex        =   19
            TabStop         =   0   'False
            Top             =   240
            Width           =   1005
            _ExtentX        =   1773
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
         Begin EMS.SmartTextBox txtRenterName 
            Height          =   315
            Left            =   7080
            TabIndex        =   20
            TabStop         =   0   'False
            Top             =   240
            Width           =   4260
            _ExtentX        =   7514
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
         Begin EMS.SmartTextBox txtOrgFax 
            Height          =   315
            Left            =   3855
            TabIndex        =   21
            TabStop         =   0   'False
            Top             =   1680
            Width           =   1485
            _ExtentX        =   2619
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
         Begin EMS.SmartTextBox txtOrgTel 
            Height          =   315
            Left            =   1395
            TabIndex        =   22
            TabStop         =   0   'False
            Top             =   1680
            Width           =   1485
            _ExtentX        =   2619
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
         Begin EMS.SmartTextBox txtOrgFullAddr 
            Height          =   675
            Left            =   1395
            TabIndex        =   23
            TabStop         =   0   'False
            Top             =   960
            Width           =   3945
            _ExtentX        =   6959
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtOrgTaxId 
            Height          =   315
            Left            =   2115
            TabIndex        =   24
            TabStop         =   0   'False
            Top             =   2040
            Width           =   3225
            _ExtentX        =   5689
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
         Begin EMS.SmartTextBox txtDccDocNo 
            Height          =   315
            Left            =   1395
            TabIndex        =   25
            TabStop         =   0   'False
            Top             =   240
            Width           =   2220
            _ExtentX        =   3916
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
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Left            =   1395
            TabIndex        =   26
            TabStop         =   0   'False
            Top             =   600
            Width           =   3945
            _ExtentX        =   6959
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
         Begin EMS.SmartTextBox txtRenterAddr 
            Height          =   315
            Left            =   7080
            TabIndex        =   27
            TabStop         =   0   'False
            Top             =   600
            Width           =   4275
            _ExtentX        =   7541
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtRenterTel 
            Height          =   315
            Left            =   7080
            TabIndex        =   28
            TabStop         =   0   'False
            Top             =   960
            Width           =   1905
            _ExtentX        =   3360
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
         Begin EMS.SmartTextBox txtRenterFax 
            Height          =   315
            Left            =   9750
            TabIndex        =   29
            TabStop         =   0   'False
            Top             =   960
            Width           =   1605
            _ExtentX        =   2831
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
         Begin EMS.SmartTextBox txtRefDocNo 
            Height          =   315
            Left            =   7080
            TabIndex        =   30
            TabStop         =   0   'False
            Top             =   1680
            Width           =   1905
            _ExtentX        =   3360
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
         Begin EMS.SmartTextBox txtRefDocDate 
            Height          =   315
            Left            =   9750
            TabIndex        =   31
            TabStop         =   0   'False
            Top             =   1680
            Width           =   1400
            _ExtentX        =   2461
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
         Begin EMS.SmartTextBox txtInvDocDate 
            Height          =   315
            Left            =   9750
            TabIndex        =   32
            TabStop         =   0   'False
            Top             =   1320
            Width           =   1400
            _ExtentX        =   2461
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
         Begin EMS.SmartTextBox txtInvDocNo 
            Height          =   315
            Left            =   7080
            TabIndex        =   33
            TabStop         =   0   'False
            Top             =   1320
            Width           =   1905
            _ExtentX        =   3360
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
         Begin EMS.SmartTextBox txtDocNo 
            Height          =   315
            Left            =   7080
            TabIndex        =   51
            TabStop         =   0   'False
            Top             =   2040
            Width           =   1905
            _ExtentX        =   3360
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
         Begin EMS.SmartTextBox txtDocDate 
            Height          =   315
            Left            =   9750
            TabIndex        =   52
            TabStop         =   0   'False
            Top             =   2040
            Width           =   1400
            _ExtentX        =   2461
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
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ศูนย์ฯ ผู้ให้เช่า"
            Height          =   195
            Left            =   60
            TabIndex        =   76
            Top             =   2460
            Width           =   1245
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ลงวันที่"
            Height          =   195
            Left            =   9195
            TabIndex        =   54
            Top             =   2100
            Width           =   480
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่หนังสือ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6135
            TabIndex        =   53
            Top             =   2100
            Width           =   840
         End
         Begin VB.Label lblBook_NO 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่หนังสืออ้างอิง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5730
            TabIndex        =   48
            Top             =   1740
            Width           =   1245
         End
         Begin VB.Label lblDocument_NO 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "อ้างอิงใบแจ้งหนี้เลขที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5505
            TabIndex        =   47
            Top             =   1380
            Width           =   1470
         End
         Begin VB.Label lblFax_2 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "โทรสาร"
            Height          =   195
            Left            =   9120
            TabIndex        =   46
            Top             =   1020
            Width           =   555
         End
         Begin VB.Label lblTel_2 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "โทรศัพท์"
            Height          =   195
            Left            =   6360
            TabIndex        =   45
            Top             =   1020
            Width           =   615
         End
         Begin VB.Label lblUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้เช่า"
            Height          =   195
            Left            =   6630
            TabIndex        =   44
            Top             =   300
            Width           =   360
         End
         Begin VB.Label lblCreate_Date 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ลงวันที่"
            Height          =   195
            Left            =   3765
            TabIndex        =   43
            Top             =   300
            Width           =   480
         End
         Begin VB.Label lblAddress 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ที่อยู่ผู้เช่า"
            Height          =   195
            Left            =   6315
            TabIndex        =   42
            Top             =   600
            Width           =   660
         End
         Begin VB.Label lblFax_1 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "โทรสาร"
            Height          =   195
            Left            =   3210
            TabIndex        =   41
            Top             =   1740
            Width           =   525
         End
         Begin VB.Label lblTel_1 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "โทรศัพท์"
            Height          =   195
            Left            =   690
            TabIndex        =   40
            Top             =   1740
            Width           =   615
         End
         Begin VB.Label lblAddress_1 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ที่อยู่ผู้ออกเอกสาร"
            Height          =   195
            Left            =   90
            TabIndex        =   39
            Top             =   960
            Width           =   1215
         End
         Begin VB.Label lblTaxID 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขประจำตัวผู้เสียภาษีอากร "
            Height          =   195
            Left            =   120
            TabIndex        =   38
            Top             =   2100
            Width           =   1965
         End
         Begin VB.Label lblOrg 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ออกเอกสาร"
            Height          =   195
            Left            =   390
            TabIndex        =   37
            Top             =   660
            Width           =   915
         End
         Begin VB.Label lblDoc_NO 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "เอกสารเลขที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   420
            TabIndex        =   36
            Top             =   300
            Width           =   885
         End
         Begin VB.Label lblDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ลงวันที่"
            Height          =   195
            Left            =   9195
            TabIndex        =   35
            Top             =   1740
            Width           =   480
         End
         Begin VB.Label lblPeriod 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            Height          =   195
            Left            =   9330
            TabIndex        =   34
            Top             =   1380
            Width           =   345
         End
      End
      Begin VB.Frame FrameTab 
         BackColor       =   &H00C0C0FF&
         Height          =   3840
         Index           =   1
         Left            =   1080
         TabIndex        =   14
         Top             =   3330
         Width           =   2085
         Begin GridEX20.GridEX grdData2 
            Height          =   2580
            Left            =   150
            TabIndex        =   49
            Top             =   180
            Width           =   10995
            _ExtentX        =   19394
            _ExtentY        =   4551
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            MethodHoldFields=   -1  'True
            ForeColorInfoText=   255
            BackColorInfoText=   15649962
            GroupByBoxInfoText=   "ลากหัวคอลัมน์มาวางที่นี่ เพื่อจัดแสดงข้อมูลเป็นกลุ่ม"
            GroupByBoxVisible=   0   'False
            BackColorGBBox  =   15649962
            DataMode        =   99
            ColumnHeaderHeight=   285
            IntProp1        =   0
            IntProp2        =   0
            IntProp7        =   0
            FormatStylesCount=   6
            FormatStyle(1)  =   "frmACCS208.frx":0708
            FormatStyle(2)  =   "frmACCS208.frx":07E8
            FormatStyle(3)  =   "frmACCS208.frx":0944
            FormatStyle(4)  =   "frmACCS208.frx":09F4
            FormatStyle(5)  =   "frmACCS208.frx":0AA8
            FormatStyle(6)  =   "frmACCS208.frx":0B80
            ImageCount      =   0
            PrinterProperties=   "frmACCS208.frx":0C38
         End
      End
      Begin VB.Frame FrameTab 
         BackColor       =   &H0080FF80&
         Height          =   3225
         Index           =   2
         Left            =   120
         TabIndex        =   56
         Top             =   3390
         Width           =   11430
         Begin EMS.SmartTextBox txtRecorePos 
            Height          =   315
            Left            =   1170
            TabIndex        =   59
            Top             =   690
            Width           =   3480
            _ExtentX        =   6138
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
         Begin EMS.ComboSelect cboRecoreName 
            Height          =   315
            Left            =   1170
            TabIndex        =   60
            Top             =   300
            Width           =   3480
            _ExtentX        =   6138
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
            RoleName        =   "ชื่อผู้บันทึก"
         End
         Begin EMS.SmartTextBox txtExaminerPos 
            Height          =   315
            Left            =   1170
            TabIndex        =   61
            Top             =   1470
            Width           =   3480
            _ExtentX        =   6138
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
            MaxLength       =   100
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
         Begin EMS.ComboSelect cboExaminerName 
            Height          =   315
            Left            =   1170
            TabIndex        =   62
            Top             =   1080
            Width           =   3480
            _ExtentX        =   6138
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
            RoleName        =   "ชื่อผู้ตรวจสอบ"
         End
         Begin EMS.SmartTextBox txtSignatoryPos3 
            Height          =   315
            Left            =   7230
            TabIndex        =   65
            Top             =   1470
            Width           =   3480
            _ExtentX        =   6138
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
         Begin EMS.SmartTextBox txtSignatoryPos1 
            Height          =   315
            Left            =   7230
            TabIndex        =   66
            Top             =   690
            Width           =   3480
            _ExtentX        =   6138
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
            MaxLength       =   100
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
         Begin EMS.SmartTextBox txtSignatoryPos2 
            Height          =   315
            Left            =   7230
            TabIndex        =   67
            Top             =   1080
            Width           =   3480
            _ExtentX        =   6138
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
            MaxLength       =   100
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
         Begin EMS.ComboSelect cboSignatoryName 
            Height          =   315
            Left            =   7230
            TabIndex        =   68
            Top             =   300
            Width           =   3480
            _ExtentX        =   6138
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
            RoleName        =   "ชื่อผู้ลงนาม"
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            BackColor       =   &H80000013&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่งบรรทัด 3"
            Height          =   195
            Left            =   5925
            TabIndex        =   72
            Top             =   1470
            Width           =   1230
         End
         Begin VB.Label lblSaveUser 
            AutoSize        =   -1  'True
            BackColor       =   &H80000013&
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อผู้ลงนาม"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   6390
            TabIndex        =   71
            Top             =   300
            Width           =   765
         End
         Begin VB.Label lblSavePosition1 
            AutoSize        =   -1  'True
            BackColor       =   &H80000013&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่งบรรทัด 1"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   5940
            TabIndex        =   70
            Top             =   690
            Width           =   1215
         End
         Begin VB.Label lblSavePosition2 
            AutoSize        =   -1  'True
            BackColor       =   &H80000013&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่งบรรทัด 2"
            Height          =   195
            Left            =   5925
            TabIndex        =   69
            Top             =   1080
            Width           =   1230
         End
         Begin VB.Label lblAuditPosition 
            AutoSize        =   -1  'True
            BackColor       =   &H80000013&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   510
            TabIndex        =   64
            Top             =   1470
            Width           =   600
         End
         Begin VB.Label lblAuditUser 
            AutoSize        =   -1  'True
            BackColor       =   &H80000013&
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อผู้ตรวจสอบ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   150
            TabIndex        =   63
            Top             =   1080
            Width           =   960
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            BackColor       =   &H80000013&
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อผู้บันทึก"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   375
            TabIndex        =   58
            Top             =   300
            Width           =   735
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            BackColor       =   &H80000013&
            BackStyle       =   0  'Transparent
            Caption         =   "ตำแหน่ง"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   510
            TabIndex        =   57
            Top             =   690
            Width           =   600
         End
      End
      Begin VB.Label lblBudgetYear 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   300
         Left            =   8640
         TabIndex        =   50
         Top             =   150
         Width           =   2940
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10560
      TabIndex        =   1
      Top             =   6705
      Width           =   1095
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "ประมวลผล"
      Height          =   375
      Left            =   0
      TabIndex        =   0
      Top             =   6705
      Width           =   1185
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10560
      TabIndex        =   74
      Top             =   6705
      Width           =   1095
   End
End
Attribute VB_Name = "frmACCS208"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Private mLock As ClsLockUI
Private Const MODULE_NAME = "frmACCS208"
Private Const SCREEN_ID = "ACCS208"
Private Const TITLE_NAME = "การเพิ่มหนี้ / ลดหนี้ / แก้ไขรหัสค่าเช่า"

Private Const MENU_NAME_0 = "ข้อมูลใบเพิ่มหนี้/ลดหนี้/แก้ไขรหัสค่าเช่า"
Private Const MENU_NAME_1 = "รายละเอียดค่าเช่า"
Private Const MENU_NAME_2 = "ผู้ลงนาม"

Private Enum COL_DETAIL
   INV_DESC
   OLD_AMT
   CORRECT_AMT
   dif_amt
   DCC_ID
   count
End Enum
   
Private Enum col
   CHK
   DCC_DOC_DATE
   DCC_DOC_NO
   BUDGET_YEAR
   RENT_MONTH_NAME
   RENTER_NAME
   INV_DOC_NO
   REF_DOC_NO
   STEP_FLAG_NAME
   
   DCC_DOC_TYPE
   ORG_ID
   org_name
   org_addr_no
   org_addr_moo
   org_addr_building
   org_addr_road
   org_addr_tumbon
   org_addr_amphur
   org_addr_postcode
   org_prv_name
   org_prv_code
   Org_Tel
   ORG_FAX
   ORG_TAX_ID
   RENT_ORG_ID
   RENT_ORG_TASK
   RENT_ORG_NAME
   DCC_ID
   SEND_RENT_ID
   SEND_RENT_DATE
   REF_DOC_DATE
   renter_id
   renter_code
   RENTER_ADDR
   RENTER_TEL
   RENTER_FAX
   RENTER_TAX_ID
   DUE_DATE
   doc_date
   RENT_TASK_CODE
   doc_no
   status
   STEP_FLAG
   REC_NAME
   REC_POS
   INV_ID
   examiner_name
   examiner_pos
   signatory_name
   signatory_pos1
   signatory_pos2
   signatory_pos3
   to_name
   INV_DOC_DATE
   create_user
   update_user
   create_datetime
   update_datetime
   has_journal
   full_addr
   count
End Enum
Private mColl As Collection

Private mCGridEx As CGridEX
Private mCGridEx2 As CGridEX
Private mCArray As CgrdArray
Private mcArray2 As CgrdArray
Private iMode As Enum_ScrMode
Private bFromS215 As Boolean
Private bFromS209 As Boolean

Private countChkGrid As Long
'วันที่เอกสารจาก - ถึง
Private sDOC_DATE_FR As String
Private sDOC_DATE_TO As String
'วันที่หนังสือจาก - ถึง
Private sSK_DATE_FR As String
Private sSK_DATE_TO As String
'วันที่เอกสารอ้างอิงจาก - ถึง
Private sINV_DATE_FR As String
Private sINV_DATE_TO As String
'วันที่หนังสืออ้างอิงจาก - ถึง
Private sSK_INV_DATE_FR As String
Private sSK_INV_DATE_TO As String

Private sORG_TASK As String
Private sDCC_DOC_NO As String
Private sDOC_NO As String
Private sDCC_DOC_TYPE As String
Private sORG_ID As String
Private sRENT_ORG_ID As String
Private sBUDGET_YEAR As String
Private sRENT_MONTH As String
Private sRENT_YEAR As String
Private sRENTER_ID As String
Private sSTEP_FLAG As String
Private sREF_INV_DOC_NO As String
Private sREF_DOC_NO As String
Private sDCC_ID As String
Private bFromS251 As Boolean
Private bFromM201 As Boolean

Public Property Let pFrom201(val As Boolean)
   bFromM201 = val
End Property

Public Property Let pFrom251(val As Boolean)
   bFromS251 = val
End Property

Public Property Let pDOC_DATE_FR(val As String)
   sDOC_DATE_FR = val
End Property

Public Property Let pDOC_DATE_TO(val As String)
   sDOC_DATE_TO = val
End Property

Public Property Let pSK_DATE_FR(val As String)
   sSK_DATE_FR = val
End Property

Public Property Let pSK_DATE_TO(val As String)
   sSK_DATE_TO = val
End Property

Public Property Let pINV_DATE_FR(val As String)
   sINV_DATE_FR = val
End Property

Public Property Let pINV_DATE_TO(val As String)
   sINV_DATE_TO = val
End Property

Public Property Let pSK_INV_DATE_FR(val As String)
   sSK_INV_DATE_FR = val
End Property

Public Property Let pSK_INV_DATE_TO(val As String)
   sSK_INV_DATE_TO = val
End Property

Public Property Let pORG_TASK(val As String)
   sORG_TASK = val
End Property

Public Property Let pDCC_ID(val As String)
   sDCC_ID = val
End Property

Public Property Let pDCC_DOC_NO(val As String)
   sDCC_DOC_NO = val
End Property

Public Property Let pRENT_ORG_ID(val As String)
   sRENT_ORG_ID = val
End Property

Public Property Let pBUDGET_YEAR(val As String)
   sBUDGET_YEAR = val
End Property

Public Property Let pRENT_MONTH(val As String)
   sRENT_MONTH = val
End Property

Public Property Let pRENT_YEAR(val As String)
   sRENT_YEAR = val
End Property

Public Property Let pFrom209(val As Boolean)
   bFromS209 = val
End Property

Public Property Let pFrom215(val As Boolean)
   bFromS215 = val
End Property
'================================= Sub Program =================================

Private Sub Set_TabMenu()
On Error GoTo ErrHandle

   Dim iX As Integer
   
   With stbMainMenu
      Call .AddMenu(MENU_NAME_0)
      Call .AddMenu(MENU_NAME_1)
      Call .AddMenu(MENU_NAME_2)

   End With
   stbMainMenu.Left = 100
   
   stbMainMenu.ZOrder (1)
   
   For iX = 0 To FrameTab.count - 1
      FrameTab(iX).Visible = False
      FrameTab(iX).Left = 100
      FrameTab(iX).Top = 3330
      FrameTab(iX).Width = 11430
      FrameTab(iX).Height = 2880
      FrameTab(iX).BackColor = &HE8EFE0
   Next
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Set_TabMenu")
   err.Raise gErrhandler.LastErrNo, "Set_TabMenu", gErrhandler.LastErrMsg
End Sub

Private Sub DoExit()
On Error GoTo ErrHandle
   
   If bFromS251 Then
      frmACCS251.FrmMainMenu = bFromM201
      Call Openform_Child(frmACCS251)
   End If
   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub InitData()
On Error GoTo ErrHandle
   
   Me.tag = SCREEN_ID
   
   cmdAdd.tag = "PROCESS"
   cmdEdit.tag = "EDIT"
   cmdAdjust.tag = "ADJUST"
   cmdSearch.tag = "SEARCH"
   cmdPrint.tag = "PRINT"
   cmdCancelProcess.tag = "CANCEL_PROCESS"
   
   Call InitForm_Style(Me, True, True)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitData")
   err.Raise gErrhandler.LastErrNo, "InitData", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
   Dim m_ColCount As Long
   Dim m_ColCount2 As Long
   Dim m_GXColumns() As GXColumn
   Dim m_GXColumns2() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEx = New CGridEX
   Set mCGridEx2 = New CGridEX
   Set mCArray = New CgrdArray
   Set mcArray2 = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, False)
   Call Grid_Init_Default(grdData2, True, True, False)
  
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เอกสาร", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เอกสาร", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่าของปีงบประมาณ", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่าของเดือน/ปี", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้เช่า", 9, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เอกสารอ้างอิงเลขที่", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อ้างถึงหนังสือที่", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นตอน", 3, jgexAlignCenter)
   
   Call AddGridColumn(m_GXColumns2, m_ColCount2, jgexText, jgexEditNone, "รหัสงาน", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns2, m_ColCount2, jgexText, jgexEditNone, "ค่าเช่าเดิม", 5, jgexAlignRight)
   Call AddGridColumn(m_GXColumns2, m_ColCount2, jgexText, jgexEditNone, "ค่าเช่าที่ถูกต้อง", 5, jgexAlignRight)
   Call AddGridColumn(m_GXColumns2, m_ColCount2, jgexText, jgexEditNone, "ผลต่าง", 5, jgexAlignRight)

   m_TotalWidth = 21

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call CrateGrid(grdData2, m_GXColumns2, m_TotalWidth)
     
   grdData.Columns(1).Width = 555
   grdData.Columns(2).Width = 1275
   grdData.Columns(3).Width = 1740
   grdData.Columns(4).Width = 1740
   grdData.Columns(5).Width = 1740
   grdData.Columns(6).Width = 4065
   grdData.Columns(7).Width = 1755
   grdData.Columns(8).Width = 1665
   grdData.Columns(9).Width = 1665

   
   Call mCArray.Init(col.count)
   Call mcArray2.Init(COL_DETAIL.count)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   Call mCGridEx2.InitObject(grdData2, mcArray2, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   grdData.AllowEdit = False
   grdData2.AllowEdit = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub cboExaminerName_Change()
On Error GoTo ErrHandle
   txtExaminerPos.Text = cboExaminerName.Position
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboExaminerName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboExaminerName_Click()
On Error GoTo ErrHandle
 txtExaminerPos.Text = cboExaminerName.Position
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboExaminerName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboRecoreName_Change()
On Error GoTo ErrHandle
   txtRecorePos.Text = cboRecoreName.Position
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboRecoreName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboRecoreName_Click()
On Error GoTo ErrHandle
txtRecorePos.Text = cboRecoreName.Position
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboRecoreName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboSignatoryName_Change()
On Error GoTo ErrHandle
   txtSignatoryPos1.Text = cboSignatoryName.Position
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboSignatoryName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboSignatoryName_Click()
On Error GoTo ErrHandle

   txtSignatoryPos1.Text = cboSignatoryName.Position
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboSignatoryName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAdjust_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim row As Long
   Dim frm As frmACCS210
   Set frm = New frmACCS210
   frm.pBudgetYear = mCArray(grdData.row, col.BUDGET_YEAR)
   frm.pDccId = mCArray(grdData.row, col.DCC_ID)
   Load frm
   frm.Show vbModal
   
   If Not frm.pSaved Then GoTo BEFORE_EXIT
   row = grdData.row
   Call A2_LstDnCnCc
   grdData.row = row
   Call FocusGrid
   
BEFORE_EXIT:
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdjust_Click")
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
   Dim row As Long
   
   row = grdData.row
   Call ClearData
   If Not A2_LstDnCnCc Then GoTo BEFORE_EXIT
   Call SetIMode(Ready)
   grdData.row = row
   Call FocusGrid
   
   mLock.UnlockUI
   Call stbMainMenu.Click_Tab(0)
   If ChkSetFocus(grdData) Then grdData.SetFocus
   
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

Private Sub cmdCancelProcess_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If MsgBox(GetMsg(Confirmation, "ยกเลิกประมวลผล"), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) <> vbYes Then
      GoTo BEFORE_EXIT
   End If
   
   If Not A2_CancelProcess Then
      GoTo BEFORE_EXIT
   Else
      Call ClearData
      Call SetIMode(Initial)
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelProcess_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDetail_Click()
On Error GoTo ErrHandle
Dim frm As frmACCL06
Dim frm2 As frmJournalTracking
   If Not mLock.LockUI Then
      Exit Sub
   End If
   

Set frm = New frmACCL06
   Load frm
   frm.Show vbModal
   
  If Not frm.SelectCancel Then
      Set frm2 = New frmJournalTracking
         frm2.P_ORG_ID = gUser.ORG_ID
         frm2.P_ORG_CENTER = gUser.ORG_CENTER
         If mCArray(grdData.row, col.DCC_DOC_TYPE) = "DN" Then
            frm2.P_DOC_TYPE = "A201"
         ElseIf mCArray(grdData.row, col.DCC_DOC_TYPE) = "CN" Then
            frm2.P_DOC_TYPE = "A202"
         End If
         frm2.P_DOC_ID = mCArray(grdData.row, col.DCC_ID)
         frm2.P_SERVICE_OPTION = frm.ServiceOption
         frm2.P_APP_CODE = "A2"
         Load frm2
         Call Openform_Child(frm2, frmMain.hwnd, True)
   End If
 
BEFORE_EXIT:
   Unload frm
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle

   countChkGrid = 0
   Call SetIMode(edit)
   mLock.UnlockUI
   Call stbMainMenu.Click_Tab(2)
   If cboRecoreName.Enabled And cboRecoreName.Visible Then cboRecoreName.SetFocus
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle

 Dim frm As frmACCS208s
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmACCS208s
   
   Load frm
   frm.Show vbModal
   
   If frm.Cancel Then GoTo BEFORE_EXIT
   
   sDCC_DOC_NO = frm.pDCC_DOC_NO
   sDOC_NO = frm.pDOC_NO
   sDCC_DOC_TYPE = frm.pDCC_DOC_TYPE
   sDOC_DATE_FR = frm.pDOC_DATE_FR
   sDOC_DATE_TO = frm.pDOC_DATE_TO
   sORG_ID = frm.pORG_ID
   sRENTER_ID = frm.pRENTER_ID
   sSTEP_FLAG = frm.pSTEP_FLAG
   sREF_DOC_NO = frm.pREF_DOC_NO
   sREF_INV_DOC_NO = frm.pREF_INV_DOC_NO
   sRENT_ORG_ID = frm.pRENT_ORG_ID
   sBUDGET_YEAR = frm.pBUDGET_YEAR
   sRENT_MONTH = frm.pRENT_MONTH
   sRENT_YEAR = frm.pRENT_YEAR
   sSK_DATE_FR = frm.pSK_DATE_FR
   sSK_DATE_TO = frm.pSK_DATE_TO
   sINV_DATE_FR = frm.pINV_DATE_FR
   sINV_DATE_TO = frm.pINV_DATE_TO
   sSK_INV_DATE_FR = frm.pSK_INV_DATE_FR
   sSK_INV_DATE_TO = frm.pSK_INV_DATE_TO
   sORG_TASK = frm.pORG_TASK
   
   If Not A2_LstDnCnCc Then
      Call SetIMode(Initial)
      GoTo BEFORE_EXIT
   End If
   Call SetIMode(Ready)
   Call FocusGrid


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

Private Function AddVar(pSASD As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim sSendRentID As String
Dim count As Long

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_LOG_IN", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_MONTH", sRENT_MONTH) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_YEAR", sRENT_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", sORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", gUser.ORG_CENTER) Then GoTo BEFORE_EXIT
   
   If sDOC_DATE_FR <> "" And sDOC_DATE_TO = "" Then sDOC_DATE_TO = sDOC_DATE_FR
   If sDOC_DATE_FR <> "" Then
         If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE_FR", sDOC_DATE_FR) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE_TO", sDOC_DATE_TO) Then GoTo BEFORE_EXIT
   End If
   
   If sSK_DATE_FR <> "" And sSK_DATE_TO = "" Then sSK_DATE_TO = sSK_DATE_FR
   If sSK_DATE_FR <> "" Then
         If Not SASDAddVar(gSaSc, pSASD, "SK_DATE_FR", sSK_DATE_FR) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, pSASD, "SK_DATE_TO", sSK_DATE_TO) Then GoTo BEFORE_EXIT
   End If
   
   If sINV_DATE_FR <> "" And sINV_DATE_TO = "" Then sINV_DATE_TO = sINV_DATE_FR
   If sINV_DATE_FR <> "" Then
         If Not SASDAddVar(gSaSc, pSASD, "INV_DATE_FR", sINV_DATE_FR) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, pSASD, "INV_DATE_TO", sINV_DATE_TO) Then GoTo BEFORE_EXIT
   End If
   
   If sSK_INV_DATE_FR <> "" And sSK_INV_DATE_TO = "" Then sSK_INV_DATE_TO = sSK_INV_DATE_FR
   If sSK_INV_DATE_FR <> "" Then
         If Not SASDAddVar(gSaSc, pSASD, "SK_INV_DATE_FR", sSK_INV_DATE_FR) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, pSASD, "SK_INV_DATE_TO", sSK_INV_DATE_TO) Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_TASK", sORG_TASK) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DCC_DOC_NO", sDCC_DOC_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DCC_DOC_TYPE", sDCC_DOC_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", sDOC_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENTER_ID", sRENTER_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STEP_FLAG", sSTEP_FLAG) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REF_DOC_NO", sREF_DOC_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REF_INV_DOC_NO", sREF_INV_DOC_NO) Then GoTo BEFORE_EXIT
   
   If sRENT_ORG_ID <> "" Then
         If Not SASDAddVar(gSaSc, pSASD, "RENT_ORG_ID", sRENT_ORG_ID) Then GoTo BEFORE_EXIT
   End If
   
   If sDCC_ID <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "FS_DCC_ID", sDCC_ID) Then GoTo BEFORE_EXIT
   End If
   
   AddVar = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVar")
   err.Raise gErrhandler.LastErrNo, "AddVar", gErrhandler.LastErrMsg
End Function

Private Function A2_CancelProcess() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   
  
   A2_CancelProcess = False
   pSASD = gSaSc.SASDAlloc
   If Not AddVar_Cancel(pSASD) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, "A2_CancelProcessDnCnCc", pSASD, rcode, CALL_SERVICE_TIMEOUT, Delete_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Delete(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   A2_CancelProcess = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_CancelProcess")
   err.Raise gErrhandler.LastErrNo, "A2_CancelProcess", gErrhandler.LastErrMsg
End Function

Private Function A2_LstDnCnCc() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim rowcount2 As Long
   Dim sData As String
   Dim i As Long
   Dim j As Long
   Dim pCode As String
   Dim cls As clsPipeData
   Dim cls2 As clsPipeData
   Dim pdata() As String
   Dim orgAddr As OrgAddressType
   Dim tmpArray As CgrdArray
   Dim tmpArray2 As CgrdArray
   
   mCArray.Clear
   Set mColl = New Collection
   pSASD = gSaSc.SASDAlloc
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A2_LstDnCnCc", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   RowCount = val(gSaSc.SASDGetValue(rcode, "RECORD_COUNT"))
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, RowPipe, RowCount, col.count, rcode)


   For i = 0 To RowCount - 1
      ReDim pdata(col.count) As String
      Call cls.SetValue(i, "RECORD")
      
      pdata(col.DCC_ID) = cls.GetValue(i)
      pdata(col.BUDGET_YEAR) = cls.GetValue(i)
      pdata(col.RENT_MONTH_NAME) = cls.GetValue(i)
      pdata(col.DCC_DOC_TYPE) = cls.GetValue(i)
      pdata(col.DCC_DOC_NO) = cls.GetValue(i)
      pdata(col.DCC_DOC_DATE) = ThaiDate(cls.GetValue(i))
      pdata(col.ORG_ID) = cls.GetValue(i)
      
      pdata(col.org_addr_no) = cls.GetValue(i)
      pdata(col.org_addr_moo) = cls.GetValue(i)
      pdata(col.org_addr_building) = cls.GetValue(i)
      pdata(col.org_addr_road) = cls.GetValue(i)
      pdata(col.org_addr_tumbon) = cls.GetValue(i)
      pdata(col.org_addr_amphur) = cls.GetValue(i)
      pdata(col.org_addr_postcode) = cls.GetValue(i)
      pdata(col.org_prv_name) = cls.GetValue(i)
      pdata(col.org_prv_code) = cls.GetValue(i)
      pdata(col.Org_Tel) = cls.GetValue(i)
      pdata(col.ORG_FAX) = cls.GetValue(i)
      pdata(col.org_name) = cls.GetValue(i)
      pdata(col.ORG_TAX_ID) = cls.GetValue(i)
      pdata(col.RENT_ORG_ID) = cls.GetValue(i)
      pdata(col.RENT_ORG_TASK) = cls.GetValue(i)
      pdata(col.RENT_ORG_NAME) = cls.GetValue(i)
      pdata(col.renter_id) = cls.GetValue(i)
      pdata(col.renter_code) = cls.GetValue(i)
      pdata(col.RENTER_NAME) = pdata(col.renter_code) & " " & cls.GetValue(i)
      pdata(col.RENTER_ADDR) = cls.GetValue(i)
      pdata(col.RENTER_TEL) = cls.GetValue(i)
      pdata(col.RENTER_FAX) = cls.GetValue(i)
      pdata(col.RENTER_TAX_ID) = cls.GetValue(i)
      pdata(col.INV_ID) = cls.GetValue(i)
      pdata(col.INV_DOC_NO) = cls.GetValue(i)
      pdata(col.REF_DOC_NO) = cls.GetValue(i)
      pdata(col.INV_DOC_DATE) = cls.GetValue(i)
      pdata(col.REF_DOC_DATE) = cls.GetValue(i)
      pdata(col.SEND_RENT_ID) = cls.GetValue(i)
      pdata(col.SEND_RENT_DATE) = ThaiDate(cls.GetValue(i))
      pdata(col.status) = cls.GetValue(i)
      pdata(col.STEP_FLAG) = cls.GetValue(i)
      pdata(col.REC_NAME) = cls.GetValue(i)
      pdata(col.REC_POS) = cls.GetValue(i)
      pdata(col.examiner_name) = cls.GetValue(i)
      pdata(col.examiner_pos) = cls.GetValue(i)
      pdata(col.signatory_name) = cls.GetValue(i)
      pdata(col.signatory_pos1) = cls.GetValue(i)
      pdata(col.signatory_pos2) = cls.GetValue(i)
      pdata(col.signatory_pos3) = cls.GetValue(i)
      pdata(col.to_name) = cls.GetValue(i)
      pdata(col.doc_no) = cls.GetValue(i)
      pdata(col.doc_date) = ThaiDate(cls.GetValue(i))
      pdata(col.DUE_DATE) = ThaiDate(cls.GetValue(i))
      'pData(COL.RENT_TASK_CODE) = cls.GetValue(i) ' -*--*-*-*-*-*-*-------******-*-*-*------*-*-*-*--
      pdata(col.create_user) = cls.GetValue(i)
      pdata(col.update_user) = cls.GetValue(i)
      pdata(col.create_datetime) = ThaiDate(cls.GetValue(i))
      pdata(col.update_datetime) = ThaiDate(cls.GetValue(i))
      pdata(col.has_journal) = cls.GetValue(i)

      orgAddr.addrNo = pdata(col.org_addr_no)
      orgAddr.addrMoo = pdata(col.org_addr_moo)
      orgAddr.addrBuilding = pdata(col.org_addr_building)
      orgAddr.addrRoad = pdata(col.org_addr_road)
      orgAddr.addrTumbon = pdata(col.org_addr_tumbon)
      orgAddr.addrAmphur = pdata(col.org_addr_amphur)
      orgAddr.addrPostCode = pdata(col.org_addr_postcode)
      orgAddr.addrPrvName = pdata(col.org_prv_name)
      orgAddr.addrPrvCode = pdata(col.org_prv_code)
      
      pdata(col.full_addr) = Format_Address(orgAddr, SHORT_ADDR)
      pdata(col.STEP_FLAG_NAME) = IIf(pdata(col.STEP_FLAG) = "M", "จัดทำเอกสาร", "ออกเลขแล้ว")
      mCArray.Add pdata
      
      
      Set cls2 = New clsPipeData
      Set tmpArray = New CgrdArray
      Set tmpArray2 = New CgrdArray
      Call tmpArray.Init(COL_DETAIL.count)
      Call tmpArray2.Init(COL_DETAIL.count)
      
      rowcount2 = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT[" & i & "]"))
      
      Call cls2.Init(gSaSc, RowPipe, rowcount2, COL_DETAIL.count, rcode)
      
      For j = 0 To rowcount2 - 1
         ReDim pdata(COL_DETAIL.count) As String
         Call cls2.SetValue(j, "RECORD[" & i & "]")
         pdata(COL_DETAIL.DCC_ID) = cls2.GetValue(j)
         pdata(COL_DETAIL.INV_DESC) = cls2.GetValue(j)
         pdata(COL_DETAIL.OLD_AMT) = Format_Money(cls2.GetValue(j))
         pdata(COL_DETAIL.CORRECT_AMT) = Format_Money(cls2.GetValue(j))
         pdata(COL_DETAIL.dif_amt) = Format_Money(cls2.GetValue(j))
         
         tmpArray.Add pdata
      Next j
      
      Call CloneMarray(tmpArray, tmpArray2)
      mColl.Add tmpArray2
      
   Next i
   A2_LstDnCnCc = True
BEFORE_EXIT:
   mCGridEx.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_LstDnCnCc")
   err.Raise gErrhandler.LastErrNo, "A2_LstDnCnCc", gErrhandler.LastErrMsg
End Function


Private Sub FocusGrid()
On Error GoTo ErrHandle
   
   Dim row As Long
   
   row = grdData.row
   
   If row < 1 Or mCArray.ItemCount <= 0 Then
      GoTo BEFORE_EXIT
   End If
   
   
   txtDccDocNo.Text = mCArray(row, col.DCC_DOC_NO)
   txtDccDocDate.Text = mCArray(row, col.DCC_DOC_DATE)
   txtOrgName.Text = mCArray(row, col.org_name)
   txtOrgFullAddr.Text = mCArray(row, col.full_addr)
   txtOrgTel.Text = mCArray(row, col.Org_Tel)
   txtOrgFax.Text = mCArray(row, col.ORG_FAX)
   txtOrgTaxId.Text = Format_TaxId(mCArray(row, col.ORG_TAX_ID))
   txtRenterName.Text = mCArray(row, col.RENTER_NAME)
   txtRenterAddr.Text = mCArray(row, col.RENTER_ADDR)
   txtRenterTel.Text = mCArray(row, col.RENTER_TEL)
   txtRenterFax.Text = mCArray(row, col.RENTER_FAX)
   txtInvDocNo.Text = mCArray(row, col.INV_DOC_NO)
   txtInvDocDate.Text = mCArray(row, col.INV_DOC_DATE)
   txtRefDocNo.Text = mCArray(row, col.REF_DOC_NO)
   txtRefDocDate.Text = mCArray(row, col.REF_DOC_DATE)
   txtDocNO.Text = mCArray(row, col.doc_no)
   txtDocDate.Text = mCArray(row, col.doc_date)

   cboRecoreName.Text = mCArray(row, col.REC_NAME)
   txtRecorePos.Text = mCArray(row, col.REC_POS)
   cboExaminerName.Text = mCArray(row, col.examiner_name)
   txtExaminerPos.Text = mCArray(row, col.examiner_pos)
   cboSignatoryName.Text = mCArray(row, col.signatory_name)
   txtSignatoryPos1.Text = mCArray(row, col.signatory_pos1)
   txtSignatoryPos2.Text = mCArray(row, col.signatory_pos2)
   txtSignatoryPos3.Text = mCArray(row, col.signatory_pos3)

   txtCreateUser.Text = mCArray(row, col.create_user)
   txtCreateDate.Text = mCArray(row, col.create_datetime)
   txtUpdateUser.Text = mCArray(row, col.update_user)
   txtUpdateDate.Text = mCArray(row, col.update_datetime)
   txtRentOrgName.Text = mCArray(row, col.RENT_ORG_NAME)
   
   If mCArray(row, col.DCC_DOC_TYPE) = "CC" Then
      cmdAdjust.Enabled = iMode = Ready And cBoolTag(cmdAdjust.tag)
   Else
      cmdAdjust.Enabled = False
   End If
   
   Call CloneMarray(mColl(row), mcArray2)
   mCGridEx2.Rebind
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FocusGrid")
   err.Raise gErrhandler.LastErrNo, "FocusGrid", gErrhandler.LastErrMsg
End Sub

'==================================== Event ====================================
Private Sub SetUI()
On Error GoTo ErrHandle
Dim i As Integer

   Call initGrid
   Call Set_TabMenu
   stbMainMenu.ShowMenu
   Call mLock.UnlockUI
   stbMainMenu.Selected(0) = True
   Call SetIMode(Initial)
   Call InitCboOffice
      
   lblBudgetYear.Caption = "ปีงบประมาณปัจจุบัน " & gUser.Default_Budget_Year
   
   i = 0
   
   Call SetCtrlProperty(ChkAll, i)
   Call SetCtrlProperty(grdData, i)
   Call SetCtrlProperty(stbMainMenu, i)
   Call SetCtrlProperty(grdData2, i)
   
   Call SetSmartTextBoxProperty(txtDccDocNo, i, True)
   Call SetSmartTextBoxProperty(txtDccDocDate, i, True, , , Align_Center)
   Call SetSmartTextBoxProperty(txtOrgName, i, True)
   Call SetSmartTextBoxProperty(txtOrgFullAddr, i, True)
   Call SetSmartTextBoxProperty(txtOrgTel, i, True)
   Call SetSmartTextBoxProperty(txtOrgFax, i, True)
   Call SetSmartTextBoxProperty(txtOrgTaxId, i, True)
   Call SetSmartTextBoxProperty(txtRenterName, i, True)
   Call SetSmartTextBoxProperty(txtRenterAddr, i, True)
   Call SetSmartTextBoxProperty(txtRenterTel, i, True)
   Call SetSmartTextBoxProperty(txtRenterFax, i, True)
   Call SetSmartTextBoxProperty(txtInvDocNo, i, True)
   Call SetSmartTextBoxProperty(txtInvDocDate, i, True)
   Call SetSmartTextBoxProperty(txtRefDocNo, i, True)
   Call SetSmartTextBoxProperty(txtRefDocDate, i, True, , , Align_Center)
   Call SetSmartTextBoxProperty(txtDocNO, i, True)
   Call SetSmartTextBoxProperty(txtDocDate, i, True, , , Align_Center)
   
   Call SetCtrlProperty(cboRecoreName, i)
   Call SetSmartTextBoxProperty(txtRecorePos, i, , , 100)
   Call SetCtrlProperty(cboExaminerName, i)
   Call SetSmartTextBoxProperty(txtExaminerPos, i, , , 100)
   Call SetCtrlProperty(cboSignatoryName, i)
   Call SetSmartTextBoxProperty(txtSignatoryPos1, i, , , 100)
   Call SetSmartTextBoxProperty(txtSignatoryPos2, i, , , 100)
   Call SetSmartTextBoxProperty(txtSignatoryPos3, i, , , 100)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetUI")
   err.Raise gErrhandler.LastErrNo, "SetUI", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New ClsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call InitData
   Call SetUI
   
   If bFromS209 Then
      sDOC_DATE_FR = gCurrentDate
      sDOC_DATE_TO = gCurrentDate
      sORG_ID = gUser.ORG_ID
      If Not A2_LstDnCnCc Then GoTo BEFORE_EXIT
      Call SetIMode(Ready)
      Call FocusGrid
   ElseIf bFromS215 Then
      If Not A2_LstDnCnCc Then GoTo BEFORE_EXIT
      Call SetIMode(Ready)
      Call FocusGrid
      cmdAdd.Visible = False
      cmdSearch.Visible = False
      cmdEdit.Visible = False
      cmdCancelProcess.Visible = False
      cmdAdjust.Visible = False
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

Private Sub Form_Activate()
On Error GoTo ErrHandle

   Call Refresh_Tab_Control(Me)

   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function CountChkbox() As Long
On Error GoTo ErrHandle
   
   Dim i As Long
   Dim count As Long
   count = 0
   For i = 0 To mCArray.ItemCount
      
      If val(mCArray(i, col.CHK)) <> 0 Then
         count = count + 1
      End If
   Next i
   CountChkbox = count
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CountChkbox")
   err.Raise gErrhandler.LastErrNo, "CountChkbox", gErrhandler.LastErrMsg
End Function

Private Sub FocusGrid_ModeEdit(Optional bChkMode As Boolean = True)
On Error GoTo ErrHandle
   Dim row As Long
   If bChkMode Then
      If (iMode <> edit Or CountChkbox > 1) Then GoTo BEFORE_EXIT
   End If
   
   row = grdData.row
   cboRecoreName.Text = mCArray(row, col.REC_NAME)
   txtRecorePos.Text = mCArray(row, col.REC_POS)
   cboExaminerName.Text = mCArray(row, col.examiner_name)
   txtExaminerPos.Text = mCArray(row, col.examiner_pos)
   cboSignatoryName.Text = mCArray(row, col.signatory_name)
   txtSignatoryPos1.Text = mCArray(row, col.signatory_pos1)
   txtSignatoryPos2.Text = mCArray(row, col.signatory_pos2)
   txtSignatoryPos3.Text = mCArray(row, col.signatory_pos3)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FocusGrid_ModeEdit")
   err.Raise gErrhandler.LastErrNo, "FocusGrid_ModeEdit", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   
   Set mCArray = Nothing
   Set mcArray2 = Nothing
   Set mCGridEx = Nothing
   Set mCGridEx2 = Nothing
   Set mLock = Nothing
   Set frmACCS208 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub grdData_Click()
On Error GoTo ErrHandle
   Call mLock.LockFilling
   If Not ChkAll.Enabled Then GoTo BEFORE_EXIT
   If grdData.col <> col.CHK + 1 Then GoTo BEFORE_EXIT
   Call mCGridEx.RefreshRowIndex(grdData.row)
   
   If val(grdData.value(col.CHK + 1)) <> 0 Then
      Call FocusGrid_ModeEdit
      If CountChkbox = mCArray.ItemCount Then ChkAll.value = vbChecked
   Else
      ChkAll.value = vbUnchecked
   End If
   
BEFORE_EXIT:
   Call mLock.UnLockFilling
   Exit Sub
ErrHandle:
   Call mLock.UnLockFilling
   Call gErrhandler.LogError(MODULE_NAME, "grdData_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_RowColChange(ByVal lastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   Call FocusGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_SelectionChange()
On Error GoTo ErrHandle
If mCArray(grdData.row, col.has_journal) = "N" Then
       cmdDetail.Visible = False
       cmdDetail.Enabled = False
   Else
      cmdDetail.Visible = True
      cmdDetail.Enabled = True
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_SelectionChange")
   err.Raise gErrhandler.LastErrNo, "grdData_SelectionChange", gErrhandler.LastErrMsg
End Sub


Private Sub stbMainMenu_Click(Index As Integer)
On Error GoTo ErrHandle
Dim iX As Integer

   For iX = 0 To FrameTab.count - 1
      FrameTab(iX).Visible = CBool(iX = Index)

   Next
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "stbMainMenu_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ChkAll_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If mLock.IsFilling Then GoTo BEFORE_EXIT
   
   Dim i As Long
   Dim row As Long
   row = grdData.row
   For i = 1 To mCArray.ItemCount
      mCArray(i, col.CHK) = ChkAll.value
   Next i
   mCGridEx.Rebind
   grdData.row = row
   Call FocusGrid_ModeEdit(False)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "ChkAll_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
  
   Call Openform_Child(frmACCS209, frmMain.hwnd, True)
   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim cls As clsValidateCboOfficer
ValidateData = False
   
   If cboRecoreName.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ชื่อผู้บันทึก"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(2)
      If cboRecoreName.Enabled Then cboRecoreName.SetFocus
      GoTo BEFORE_EXIT
   End If

   If txtRecorePos.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่งผู้บันทึก"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(2)
      If txtRecorePos.Enabled Then txtRecorePos.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboExaminerName.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ชื่อผู้ตรวจสอบ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(2)
      If cboExaminerName.Enabled Then cboExaminerName.SetFocus
      GoTo BEFORE_EXIT
   End If

   If txtExaminerPos.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่งผู้ตรวจสอบ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(2)
      If txtExaminerPos.Enabled Then txtExaminerPos.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboSignatoryName.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ชื่อผู้ลงนาม"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(2)
      If cboSignatoryName.Enabled Then cboSignatoryName.SetFocus
      GoTo BEFORE_EXIT
   End If

   If txtSignatoryPos1.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่งผู้ลงนาม 1"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(2)
      If txtSignatoryPos1.Enabled Then txtSignatoryPos1.SetFocus
      GoTo BEFORE_EXIT
   End If
   Set cls = New clsValidateCboOfficer
   
   If Not cls.AddCombo(cboRecoreName, True) Then
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(2)
      If cboRecoreName.Enabled Then cboRecoreName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not cls.AddCombo(cboExaminerName, True) Then
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(2)
      If cboExaminerName.Enabled Then cboExaminerName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not cls.AddCombo(cboSignatoryName, True) Then
      mLock.UnlockUI
      Call stbMainMenu.Click_Tab(2)
      If cboSignatoryName.Enabled Then cboSignatoryName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not cls.Validate Then GoTo BEFORE_EXIT
      
      
ValidateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub cmdSave_Click()
On Error GoTo ErrHandle


   Dim row As Long
   If Not mLock.LockUI Then
      Exit Sub
   End If

   row = grdData.row
   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not A2_UpdDnCnCc Then GoTo BEFORE_EXIT
   Call ClearData
   If Not A2_LstDnCnCc Then GoTo BEFORE_EXIT
   Call SetIMode(Ready)
   grdData.row = row
   Call FocusGrid
   mLock.UnlockUI
   Call stbMainMenu.Click_Tab(0)
   If ChkSetFocus(grdData) Then grdData.SetFocus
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


Private Function AddVar_Upd(pSASD As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim sInvId As String
Dim count As Long

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REC_NAME", Trim$(cboRecoreName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REC_POS", Trim$(txtRecorePos.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EXAMINER_NAME", Trim$(cboExaminerName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EXAMINER_POS", Trim$(txtExaminerPos.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SIGNATORY_NAME", Trim$(cboSignatoryName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SIGNATORY_POS1", Trim$(txtSignatoryPos1.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SIGNATORY_POS2", Trim$(txtSignatoryPos2.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SIGNATORY_POS3", Trim$(txtSignatoryPos3.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CURR_BUDGET_YEAR", gUser.Default_Budget_Year) Then GoTo BEFORE_EXIT
   count = 0
   For i = 0 To mCArray.ItemCount - 1
      If val(mCArray(i + 1, col.CHK)) <> 0 Then
         sInvId = mCArray(i + 1, col.DCC_ID)
         If Not SASDAddVar_Array(gSaSc, pSASD, "DCC_ID", sInvId, count) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "BUDGET_YEAR", mCArray(i + 1, col.BUDGET_YEAR), count) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "ORG_ID", mCArray(i + 1, col.ORG_ID), count) Then GoTo BEFORE_EXIT
         count = count + 1
      End If
   Next i
   
   If Not SASDAddVar(gSaSc, pSASD, "RECORD_COUNT", count) Then GoTo BEFORE_EXIT
   
   
   If count = 0 Then
      If iMode = edit Then
         Call GetResMsg(0, "กรุณาเลือกรายการที่ต้องการแก้ไข อย่างน้อย 1 รายการ", , vbExclamation, MSG_TITLE_EXCLAMATION)
      Else
         Call GetResMsg(0, "กรุณาเลือกรายการที่ต้องการพิมพ์ อย่างน้อย 1 รายการ", , vbExclamation, MSG_TITLE_EXCLAMATION)
      End If
      mLock.UnlockUI
      If grdData.Enabled Then grdData.SetFocus
      grdData.col = 1
      GoTo BEFORE_EXIT
   End If
   
   
   AddVar_Upd = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVar_Upd")
   err.Raise gErrhandler.LastErrNo, "AddVar_Upd", gErrhandler.LastErrMsg
End Function

Private Function AddVar_Cancel(pSASD As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim sInvId As String
Dim count As Long

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT
   count = 0
   For i = 0 To mCArray.ItemCount - 1
      If val(mCArray(i + 1, col.CHK)) <> 0 Then
         sInvId = mCArray(i + 1, col.DCC_ID)
         If Not SASDAddVar_Array(gSaSc, pSASD, "DCC_ID", sInvId, count) Then GoTo BEFORE_EXIT
         count = count + 1
      End If
   Next i
   
   If Not SASDAddVar(gSaSc, pSASD, "RECORD_COUNT", count) Then GoTo BEFORE_EXIT
   
   
   If count = 0 Then
      Call GetResMsg(0, "กรุณาเลือกรายการที่ต้องการยกเลิกประมวลผล อย่างน้อย 1 รายการ", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If grdData.Enabled Then grdData.SetFocus
      grdData.col = 1
      GoTo BEFORE_EXIT
   End If
   
   AddVar_Cancel = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVar_Cancel")
   err.Raise gErrhandler.LastErrNo, "AddVar_Cancel", gErrhandler.LastErrMsg
End Function

Private Function A2_UpdDnCnCc() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long

   pSASD = gSaSc.SASDAlloc
   If Not AddVar_Upd(pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A2_UpdDnCnCc", pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT
   Call GetResMsg(0, GetMsg(Edit_Data_Ready), , vbInformation, MSG_TITLE_INFORMATION)
   A2_UpdDnCnCc = True

BEFORE_EXIT:
    Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_UpdDnCnCc")
   err.Raise gErrhandler.LastErrNo, "A2_UpdDnCnCc", gErrhandler.LastErrMsg
End Function

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

  Dim errcode As Long
   Dim mclsRep As clsReport
   Dim frm As frmACCS206p
   Dim bFormal As Boolean
   Dim bThaiNumber As Boolean
   
   Set frm = New frmACCS206p

   Dim pSASD As Long
   Dim rcode As Long



   pSASD = gSaSc.SASDAlloc
   If Not AddVar_Upd(pSASD) Then GoTo BEFORE_EXIT
   
   
'   Load frm
'   frm.Show vbModal

'   If frm.pCancel Then GoTo BEFORE_EXIT
'   bFormal = frm.pFormal
'   bThaiNumber = frm.pFontThai
   
   bFormal = False
   bThaiNumber = False
   
   Load frmPreview
   Set mclsRep = New clsRptACCF203
   Set mclsRep.VSPrinter = frmPreview.mSVSP
   Call mclsRep.AddParam(pSASD, "PSASD")
   Call mclsRep.AddParam(bThaiNumber, "THAI_NUMBER")
   Call mclsRep.AddParam(bFormal, "FORMAL")
   If Not mclsRep.Previews(errcode) Then GoTo BEFORE_EXIT
   Call Openform_Child(frmPreview, frmMain.hwnd, True)
   
   

BEFORE_EXIT:
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrint_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   Call DoExit

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub InitCboOffice()
On Error GoTo ErrHandle

   cboExaminerName.Clone = gCboOfficer
   cboExaminerName.LockLevel = cbsOffice
   cboRecoreName.Clone = gCboOfficer
   cboRecoreName.LockLevel = cbsOffice
   cboSignatoryName.Clone = gCboOfficer
   cboSignatoryName.LockLevel = cbsOffice
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCboOffice")
   err.Raise gErrhandler.LastErrNo, "InitCboOffice", gErrhandler.LastErrMsg
End Sub


Private Sub EnableControl(value As Boolean)
On Error GoTo ErrHandle
   
   ChkAll.Enabled = value
   cboExaminerName.Enabled = value
   cboRecoreName.Enabled = value
   cboSignatoryName.Enabled = value
   txtRecorePos.Locked = Not value
   txtExaminerPos.Locked = Not value
   txtSignatoryPos1.Locked = Not value
   txtSignatoryPos2.Locked = Not value
   txtSignatoryPos3.Locked = Not value
   grdData.AllowEdit = value
   grdData.Enabled = value
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EnableControl")
   err.Raise gErrhandler.LastErrNo, "EnableControl", gErrhandler.LastErrMsg
End Sub

Private Sub ClearData()
On Error GoTo ErrHandle
   
   Dim ctrl As control
   
   For Each ctrl In Me.Controls
      
      Call ClearControlData(ctrl)
   Next ctrl
   
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEx.Rebind
   End If
   
    If mcArray2.ItemCount > 0 Then
      mcArray2.Clear
      mCGridEx2.Rebind
   End If
          
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearData")
   err.Raise gErrhandler.LastErrNo, "ClearData", gErrhandler.LastErrMsg
End Sub

Private Sub SetIMode(sMode As Enum_ScrMode)
On Error GoTo ErrHandle

     
   If sMode = Ready And mCArray.ItemCount <= 0 Then sMode = Initial
      
   Call SetMode(Me, sMode)
   Select Case sMode
      
      Case Initial
            If Not bFromS215 Then Call ClearData
            Call EnableControl(False)
            grdData.Enabled = True
            cmdAdjust.Visible = False
            cmdCancelProcess.Visible = False
            cmdDetail.Visible = False
            cmdDetail.Enabled = False
      Case Add, edit
            cmdAdjust.Visible = False
            cmdCancelProcess.Visible = False
            
            cmdDetail.Visible = False
            cmdDetail.Enabled = False
            If sMode = edit Then
               Call EnableControl(True)
            Else
               Call EnableControl(False)
            End If
      Case Ready
         cmdAdjust.Visible = True
         cmdCancelProcess.Visible = True
         Call EnableControl(False)
         grdData.Enabled = True
         grdData.AllowEdit = True
         ChkAll.Enabled = True
         

            
   End Select
   iMode = sMode
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetIMode")
   err.Raise gErrhandler.LastErrNo, "SetIMode", gErrhandler.LastErrMsg
End Sub

