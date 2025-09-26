VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS149 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7860
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11925
   Enabled         =   0   'False
   LinkTopic       =   "Form1"
   ScaleHeight     =   7860
   ScaleWidth      =   11925
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4130
      TabIndex        =   13
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   5520
      TabIndex        =   14
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2750
      TabIndex        =   12
      Top             =   6720
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6675
      Left            =   0
      TabIndex        =   20
      Top             =   0
      Width           =   11715
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   2
         Left            =   8595
         Style           =   1  'Graphical
         TabIndex        =   52
         TabStop         =   0   'False
         Top             =   240
         Width           =   315
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         Height          =   555
         Left            =   120
         TabIndex        =   45
         Top             =   4155
         Width           =   11475
         Begin VB.CommandButton cmdEquipmentAdd 
            Caption         =   "เพิ่มเครื่องจักรกล"
            Height          =   330
            Left            =   8145
            TabIndex        =   3
            Top             =   135
            Width           =   1590
         End
         Begin VB.CommandButton cmdEquipmentDelete 
            Caption         =   "ลบเครื่องจักรกล"
            Height          =   330
            Left            =   9810
            TabIndex        =   4
            Top             =   135
            Width           =   1590
         End
      End
      Begin VB.CommandButton cmdDoc 
         Caption         =   "..."
         Height          =   330
         Left            =   5760
         TabIndex        =   44
         TabStop         =   0   'False
         Top             =   225
         Width           =   375
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         Height          =   1470
         Left            =   120
         TabIndex        =   34
         Top             =   4650
         Width           =   11475
         Begin EMS.ComboSelect cboComm1Name 
            Height          =   315
            Left            =   1650
            TabIndex        =   7
            Top             =   630
            Width           =   2130
            _ExtentX        =   3757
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
            RoleName        =   "ผู้ตรวจเครื่องจักรกล"
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   1
            Left            =   5370
            Style           =   1  'Graphical
            TabIndex        =   43
            TabStop         =   0   'False
            Top             =   240
            Width           =   315
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   0
            Left            =   2895
            Style           =   1  'Graphical
            TabIndex        =   36
            TabStop         =   0   'False
            Top             =   240
            Width           =   315
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   0
            Left            =   1665
            TabIndex        =   5
            Top             =   240
            Width           =   1185
            _ExtentX        =   2090
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   1
            Left            =   4140
            TabIndex        =   6
            Top             =   240
            Width           =   1185
            _ExtentX        =   2090
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtComm1Pos 
            Height          =   315
            Left            =   1650
            TabIndex        =   46
            Top             =   1020
            Width           =   2130
            _ExtentX        =   3757
            _ExtentY        =   556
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
         Begin EMS.SmartTextBox txtComm2Pos 
            Height          =   315
            Left            =   5430
            TabIndex        =   48
            Top             =   1020
            Width           =   2130
            _ExtentX        =   3757
            _ExtentY        =   556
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
         Begin EMS.SmartTextBox txtComm3Pos 
            Height          =   315
            Left            =   9240
            TabIndex        =   50
            Top             =   1020
            Width           =   2130
            _ExtentX        =   3757
            _ExtentY        =   556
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
         Begin EMS.ComboSelect cboComm2Name 
            Height          =   315
            Left            =   5430
            TabIndex        =   8
            Top             =   660
            Width           =   2130
            _ExtentX        =   3757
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
            RoleName        =   "ผู้ตรวจเครื่องจักรกล"
         End
         Begin EMS.ComboSelect cboComm3Name 
            Height          =   315
            Left            =   9240
            TabIndex        =   9
            Top             =   660
            Width           =   2130
            _ExtentX        =   3757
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
            RoleName        =   "ผู้ตรวจเครื่องจักรกล"
         End
         Begin VB.Label Label6 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ตำแหน่ง"
            Height          =   165
            Index           =   1
            Left            =   8550
            TabIndex        =   51
            Top             =   1020
            Width           =   600
         End
         Begin VB.Label Label6 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ตำแหน่ง"
            Height          =   165
            Index           =   0
            Left            =   4740
            TabIndex        =   49
            Top             =   1020
            Width           =   600
         End
         Begin VB.Label Label6 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ตำแหน่ง"
            Height          =   165
            Index           =   2
            Left            =   960
            TabIndex        =   47
            Top             =   1020
            Width           =   600
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ผู้ตรวจเครื่องจักรกล"
            Height          =   195
            Left            =   7740
            TabIndex        =   40
            Top             =   660
            Width           =   1395
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ผู้ตรวจเครื่องจักรกล"
            Height          =   195
            Left            =   3960
            TabIndex        =   39
            Top             =   660
            Width           =   1395
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ผู้ตรวจเครื่องจักรกล"
            Height          =   195
            Left            =   180
            TabIndex        =   38
            Top             =   660
            Width           =   1395
         End
         Begin VB.Label Label3 
            BackColor       =   &H00FFFFFF&
            Caption         =   "เสร็จวันที่"
            Height          =   240
            Left            =   3360
            TabIndex        =   37
            Top             =   270
            Width           =   690
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ทำการตรวจสอบวันที่"
            Height          =   195
            Left            =   180
            TabIndex        =   35
            Top             =   270
            Width           =   1425
         End
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   435
         Left            =   120
         TabIndex        =   21
         Top             =   6120
         Width           =   11535
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   540
            TabIndex        =   22
            TabStop         =   0   'False
            Top             =   60
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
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
         Begin EMS.SmartTextBox txtCreateDate 
            Height          =   315
            Left            =   3360
            TabIndex        =   23
            TabStop         =   0   'False
            Top             =   60
            Width           =   2175
            _ExtentX        =   3836
            _ExtentY        =   556
            Alignment       =   2
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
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
            Left            =   6480
            TabIndex        =   24
            TabStop         =   0   'False
            Top             =   60
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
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
            Left            =   9600
            TabIndex        =   25
            TabStop         =   0   'False
            Top             =   60
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            Alignment       =   2
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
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
         Begin VB.Label Label57 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   0
            TabIndex        =   29
            Top             =   60
            Width           =   555
         End
         Begin VB.Label Label56 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2700
            TabIndex        =   28
            Top             =   60
            Width           =   855
         End
         Begin VB.Label Label55 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8640
            TabIndex        =   27
            Top             =   60
            Width           =   915
         End
         Begin VB.Label Label54 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5760
            TabIndex        =   26
            Top             =   60
            Width           =   735
         End
      End
      Begin GridEX20.GridEX GridData 
         Height          =   3120
         Left            =   120
         TabIndex        =   30
         Top             =   1035
         Width           =   11505
         _ExtentX        =   20294
         _ExtentY        =   5503
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         MethodHoldFields=   -1  'True
         GroupByBoxVisible=   0   'False
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmEMSS149.frx":0000
         FormatStyle(2)  =   "frmEMSS149.frx":015C
         FormatStyle(3)  =   "frmEMSS149.frx":020C
         FormatStyle(4)  =   "frmEMSS149.frx":02C0
         FormatStyle(5)  =   "frmEMSS149.frx":0398
         FormatStyle(6)  =   "frmEMSS149.frx":0450
         FormatStyle(7)  =   "frmEMSS149.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmEMSS149.frx":0550
      End
      Begin EMS.SmartTextBox txtYear 
         Height          =   315
         Left            =   4005
         TabIndex        =   2
         Top             =   600
         Width           =   1005
         _ExtentX        =   1773
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   9999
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
      Begin EMS.SmartTextBox txtAuditNo 
         Height          =   315
         Left            =   7380
         TabIndex        =   31
         TabStop         =   0   'False
         Top             =   630
         Width           =   1005
         _ExtentX        =   1773
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         InputStyle      =   1
         MaxValue        =   9999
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   2
         Left            =   7365
         TabIndex        =   1
         Top             =   240
         Width           =   1185
         _ExtentX        =   2090
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         BackColor       =   16777215
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtDocNo 
         Height          =   315
         Left            =   4020
         TabIndex        =   0
         Top             =   240
         Width           =   1725
         _ExtentX        =   3043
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
      Begin VB.Label Label11 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เมื่อวันที่ "
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   6690
         TabIndex        =   42
         Top             =   240
         Width           =   630
      End
      Begin VB.Label lblDoc 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่จัดทำ"
         ForeColor       =   &H000000FF&
         Height          =   255
         Left            =   2580
         TabIndex        =   41
         Top             =   240
         Width           =   1335
      End
      Begin VB.Label lblYear 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   2940
         TabIndex        =   33
         Top             =   630
         Width           =   990
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ครั้งที่"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   6750
         TabIndex        =   32
         Top             =   630
         Width           =   495
      End
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "จัดทำบัญชี"
      Height          =   375
      Left            =   0
      TabIndex        =   10
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1380
      TabIndex        =   11
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9000
      TabIndex        =   17
      Top             =   6720
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10380
      TabIndex        =   19
      Top             =   6720
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   18
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdFlag 
      Caption         =   "อนุมัติ"
      Height          =   375
      Left            =   6915
      TabIndex        =   15
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdNoFlag 
      Caption         =   "ยกเลิกอนุมัติ"
      Height          =   375
      Left            =   6915
      TabIndex        =   16
      Top             =   6720
      Width           =   1335
   End
End
Attribute VB_Name = "frmEMSS149"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const TITLE_NAME = "การตรวจสอบสภาพเครื่องจักรกลระหว่างปี"
Private Const MODULE_NAME = "frmEMSS149"
Private Const SCREEN_ID = "EMSS149"

Private Const CONST_COL_COUNT = 25
Private Const CONST_COUNT = 0
Private Const CONST_DOH_NO = 1
Private Const CONST_CHASSIS_NUM = 2
Private Const CONST_ENGINE_CUR_NUM = 3
Private Const CONST_EQ_STATUS_NAME = 4 'สถานะ
Private Const CONST_EQ_STATUS_LOST = 5
Private Const CONST_RENT_LATEST_DATE = 6
Private Const CONST_EQ_IND_ID = 7 'สภาพ
Private Const CONST_EQ_IND_DATE = 8
Private Const CONST_METER = 9
Private Const CONST_FLAG_OPINION_KEEP = 10
Private Const CONST_FLAG_OPINION_SALE = 11
Private Const CONST_FLAG_OPINION_TRANSFER = 12
Private Const CONST_REMARK = 13
Private Const CONST_OLD_EQ_IND_ID = 14
Private Const CONST_ENGINE_NUM = 15
Private Const CONST_OLD_EQ_IND_DATE = 16
Private Const CONST_EQ_STATUS = 17 'สถานะ
Private Const CONST_AUDIT_ID = 18
Private Const CONST_FLAG_OPTION = 19
Private Const CONST_DOH_ID = 20
Private Const CONST_DISPOSAL_DATE = 21
Private Const CONST_SYSDATE = 22
Private Const CONST_RECEIPT_DATE = 23
Private Const CONST_JN2_DOC_DATE = 24

Private Const CD_DOC_DATE = 2
Private Const CD_DETAIL_START_DATE = 0
Private Const CD_DETAIL_END_DATE = 1
Private Const Check_True As String = -1
Private Const Check_False As String = 0

Private BUDGET_EQUIP_TYPE As String
Private mSCREEN_NO As String
Private Org_ID As String
Private Org_Center As String
Private mAUDIT_ID As String
Private mUPD_EQUIP_STATUS As String
Private mLock As clsLockUI
Private mCArray As CgrdArray
Private mCGridEX As CGridEX
Private mOldDocNo As String

Private iMode As Enum_ScrMode
Private createDateTime As String




Private Sub cboComm1Name_Change()
On Error GoTo ErrHandle
   txtComm1Pos.Text = cboComm1Name.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboComm1Name_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboComm1Name_Click()
On Error GoTo ErrHandle
   txtComm1Pos.Text = cboComm1Name.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboComm1Name_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboComm2Name_Change()
On Error GoTo ErrHandle
   txtComm2Pos.Text = cboComm2Name.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboComm2Name_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboComm2Name_Click()
On Error GoTo ErrHandle

   txtComm2Pos.Text = cboComm2Name.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboComm2Name_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboComm3Name_Change()
On Error GoTo ErrHandle

   txtComm3Pos.Text = cboComm3Name.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboComm3Name_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboComm3Name_Click()
On Error GoTo ErrHandle

   txtComm3Pos.Text = cboComm3Name.Text2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboComm3Name_Click")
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


   iMode = Add
   Call ClearField
   Call modUtil.SetMode(Me, iMode)
   Call SetButton(iMode)
   Call EnableGrid(True)
   txtDocNo.Text = ""
   mLock.UnlockUI
   txtDocNo.SetFocus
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

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If iMode = edit Then
      txtDocNo.Text = mOldDocNo
      Call LoadData
      iMode = Ready
   ElseIf iMode = Add Then
      Call ClearField
      txtDocNo.Text = ""
      iMode = Initial
   End If
   Call modUtil.SetMode(Me, iMode)
   Call SetButton(iMode)
   Call EnableGrid(False)
   
   cmdCancel.Visible = False
   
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

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
Call ClickCalendar(mskDate(Index))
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

Private Function DeleteData() As Boolean
On Error GoTo ErrHandle
Dim sData As String
Dim pSASD As Long
Dim rcode As Long
Dim sBUDGET_YEAR As String

DeleteData = False

   sBUDGET_YEAR = Trim$(txtYear.Text)

   pSASD = gSaSc.SASDAlloc

   'Input Data
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", Org_Center) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CREATE_DATETIME", createDateTime) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "AUDIT_ID", mAUDIT_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "AUDIT_NO", Trim$(txtAuditNo.Text)) Then GoTo BEFORE_EXIT
   'ระหว่างปี AUDIT_TYPE  = N
   If Not SASDAddVar(gSaSc, pSASD, "AUDIT_TYPE", "N") Then GoTo BEFORE_EXIT



   If Not CallService(gSaSc, "E1_DelEquipAuditBetween", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Delete(gSaSc, rcode) Then GoTo BEFORE_EXIT

DeleteData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function
Private Sub MycmdDelete_Click()
On Error GoTo ErrHandle
Dim sDetail As String

   sDetail = Replace(TITLE_NAME, "ข้อมูล", "")
   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   If Not DeleteData Then GoTo BEFORE_EXIT
   iMode = Initial
   Call ClearField
   Call SetButton(iMode)
   Call SetMode(Me, iMode)
   txtDocNo.Text = ""
   mLock.UnlockUI
   txtDocNo.SetFocus
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MycmdDelete_Click")
   Err.Raise gErrhandler.LastErrNo, "MycmdDelete_Click", gErrhandler.LastErrMsg
End Sub
Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   iMode = edit
   Call modUtil.SetMode(Me, iMode)
   Call SetButton(iMode)
   Call EnableGrid(True)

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

Private Sub cmdEquipmentDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim sDetail  As String

   sDetail = "เครื่องจักรกล"
   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then GoTo BEFORE_EXIT
   Call RemoveDetail
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEquipmentDelete_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function RemoveDetail() As Boolean
On Error GoTo ErrHandle
RemoveDetail = False
   Dim i As Long
   Dim tmpRow As Long
   tmpRow = GridData.row
   Call mCArray.Remove(GridData.row)
   
   For i = 1 To mCArray.ItemCount
      mCArray(i, CONST_COUNT) = i
   Next i
   
   mCGridEX.Rebind
   If tmpRow >= mCArray.ItemCount Then tmpRow = mCArray.ItemCount
   GridData.row = tmpRow
RemoveDetail = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RemoveDetail")
   Err.Raise gErrhandler.LastErrNo, "RemoveDetail", gErrhandler.LastErrMsg
End Function
Private Sub cmdExit_Click()
On Error GoTo ErrHandle
Dim w As Integer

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

Private Sub cmdFlag_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call MycmdFlag_Click
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFlag_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdNoFlag_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call MycmdNoFlag_Click
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdNoFlag_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
Dim mErrCode As Long
Dim rpt As clsReport
   If Not mLock.LockUI Then
      Exit Sub
   End If
      Load frmPreview
      Set rpt = New clsRptEMSF105
      Set rpt.VSPrinter = frmPreview.mSVSP
      Call rpt.AddParam(gCurrBudgetEquipType, "BUDGET_EQUIP_TYPE")
      Call rpt.AddParam(txtYear.Text, "BUDGET_YEAR")
      Call rpt.AddParam(txtAuditNo.Text, "AUDIT_NO")
      Call rpt.AddParam(txtDocNo.Text, "DOC_NO")

      If Not rpt.Previews(mErrCode) Then
         GoTo BEFORE_EXIT
      End If
      Call Openform_Child(frmPreview, frmMain.hwnd, True)
      
      Set frmPreview = Nothing
      Set rpt = Nothing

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
   
   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not ValidateDetail Then GoTo BEFORE_EXIT
   If iMode = Add Then
      If Not InsertData Then GoTo BEFORE_EXIT
      iMode = Ready
   ElseIf iMode = edit Then
      If Not UpdateData Then GoTo BEFORE_EXIT
      iMode = Ready
   End If
   Call LoadData
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   Call EnableGrid(False)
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

Private Sub cmdEquipmentAdd_Click()
On Error GoTo ErrHandle

   Dim lookUpArray As CgrdArray
   Dim frm As frmEMSS154
   Dim i As Long
   Dim j As Long
   Dim Index As Long
   Dim pData() As String
   
   Set frm = New frmEMSS154
   
   If Trim$(txtYear.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblYear.Caption, "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   frm.BUDGET_YEAR = Trim$(txtYear.Text)
   Load frm

   frm.Show vbModal
   If frm.Cencel Then GoTo BEFORE_EXIT
   Set lookUpArray = frm.mArray
   
   ReDim pData(CONST_COL_COUNT - 1) As String
   
   Index = 1
BEGIN_LOOP:
   For i = Index To lookUpArray.ItemCount
      Index = i + 1
      If lookUpArray(i, frm.CHECK_BOX) = "" Or lookUpArray(i, frm.CHECK_BOX) = "0" Then GoTo BEGIN_LOOP
      If Not ValidateDupDoh(lookUpArray(i, frm.DOH_ID), 0) Then GoTo BEGIN_LOOP
      
      pData(CONST_COUNT) = mCArray.ItemCount + 1
      pData(CONST_DOH_NO) = lookUpArray(i, frm.DOH_NO)
      pData(CONST_DOH_ID) = lookUpArray(i, frm.DOH_ID)
      pData(CONST_ENGINE_NUM) = lookUpArray(i, frm.ENGINE_NUM)
      
      pData(CONST_EQ_STATUS) = lookUpArray(i, frm.EQ_STATUS)
      
      pData(CONST_CHASSIS_NUM) = lookUpArray(i, frm.CHASSIS_NUM)
      pData(CONST_ENGINE_CUR_NUM) = lookUpArray(i, frm.ENGINE_CUR_NUM)
      pData(CONST_EQ_STATUS_NAME) = lookUpArray(i, frm.EQ_STATUS_NAME)
      pData(CONST_FLAG_OPINION_KEEP) = 0
      pData(CONST_FLAG_OPINION_SALE) = 0
      pData(CONST_FLAG_OPINION_TRANSFER) = 0
     
      pData(CONST_EQ_STATUS_LOST) = 0
      
      pData(CONST_RENT_LATEST_DATE) = lookUpArray(i, frm.RENT_LATEST_DATE)
      pData(CONST_EQ_IND_ID) = lookUpArray(i, frm.EQ_IND_ID)
      
      pData(CONST_EQ_IND_DATE) = lookUpArray(i, frm.EQ_IND_DATE)
      pData(CONST_REMARK) = lookUpArray(i, frm.Remark)
      pData(CONST_METER) = lookUpArray(i, frm.METER)
      pData(CONST_AUDIT_ID) = ""
      pData(CONST_DISPOSAL_DATE) = lookUpArray(i, frm.DISPOSAL_DATE)
    ' pData(CONST_SYSDATE) = lookUpArray(i, frm.SYSDATE)
      
      pData(CONST_OLD_EQ_IND_DATE) = pData(CONST_EQ_IND_DATE)
      pData(CONST_OLD_EQ_IND_ID) = pData(CONST_EQ_IND_ID)
      
      mCArray.Add pData
      
   Next i
   
   mCGridEX.Rebind
   
BEFORE_EXIT:
   Unload frm
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEquipmentAdd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDoc_Click()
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
   Call gErrhandler.LogError(MODULE_NAME, "cmdDoc_Click")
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

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   mSCREEN_NO = SCREEN_ID & "-" & gCurrBudgetEquipType
   Me.tag = mSCREEN_NO
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdDoc.tag = "SEARCH"
   cmdPrint.tag = "PRINT"
   cmdFlag.tag = "APPROVE"
   cmdNoFlag.tag = "CANCEL_APPROVE"


   BUDGET_EQUIP_TYPE = gCurrBudgetEquipType
   Org_ID = gUser.Org_ID
   Org_Center = gUser.Org_Center
   
   cmdDate(CD_DOC_DATE).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(CD_DETAIL_END_DATE).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(CD_DETAIL_START_DATE).Picture = LoadResPicture("CALENDAR", 0)
   
   'SetName
   frmMain.lblScreenName = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID
   
   Call modUtil.InitForm_Style(Me, True, True, True)
   iMode = Initial
   
   Call modUtil.SetMode(Me, iMode)
   Call SetButton(iMode)
   Call LoadOfficer
   
   
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   Call initGrid
   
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

Private Sub LoadOfficer()
On Error GoTo ErrHandle

   If gCboOfficer Is Nothing Then GoTo BEFORE_EXIT

   cboComm1Name.Clone = gCboOfficer
   cboComm1Name.LockLevel = cbsOffice

   cboComm2Name.Clone = gCboOfficer
   cboComm2Name.LockLevel = cbsOffice
   
   cboComm3Name.Clone = gCboOfficer
   cboComm3Name.LockLevel = cbsOffice
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadOfficer")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub initGrid()
 On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

   Call Grid_Init_Default(GridData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขตัวรถ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องยนต์", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "สูญไป", 2, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ใช้งานหลังสุด", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditDropDown, "สภาพ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ตรวจสภาพ", 3, jgexAlignCenter, jgexButtonEllipsis, 10)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "มิเตอร์", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "ควรเก็บ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "ควรจำหน่าย", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "ควรโอน", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "หมายเหตุ", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "EQ_STATUS", 1, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "AUDIT_ID", 1, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "FLAG_OPTION", 1, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "DISPOSAL_DATE", 1, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "SYS_DATE", 1, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "RECEIPT_DATE", 1, jgexAlignLeft, , , False)


   m_TotalWidth = 23

   Call CrateGrid(GridData, m_GXColumns, m_TotalWidth)
     
   GridData.Columns(CONST_EQ_IND_ID + 1).HasValueList = True
   GridData.Columns(CONST_EQ_IND_ID + 1).ValueList.Add gEqind.Notuse, gEqind.Notuse & " " & gEqind.Notuse_name
   GridData.Columns(CONST_EQ_IND_ID + 1).ValueList.Add gEqind.VaryDecay, gEqind.VaryDecay & " " & gEqind.VaryDecay_name
   GridData.Columns(CONST_EQ_IND_ID + 1).ValueList.Add gEqind.Decay, gEqind.Decay & " " & gEqind.Decay_name
   GridData.Columns(CONST_EQ_IND_ID + 1).ValueList.Add gEqind.Enough, gEqind.Enough & " " & gEqind.Enough_name
   GridData.Columns(CONST_EQ_IND_ID + 1).ValueList.Add gEqind.Good, gEqind.Good & " " & gEqind.Good_name
   GridData.Columns(CONST_EQ_IND_ID + 1).ValueList.Add gEqind.VeryGood, gEqind.VeryGood & " " & gEqind.VeryGood_name
      
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEX.InitObject(GridData, mCArray, , False)
   
   mCGridEX.ColumnFormat(CONST_DOH_NO + 1) = cfNone
   mCGridEX.ColumnFormat(CONST_DOH_NO + 1) = cfNone
   mCGridEX.ColumnFormat(CONST_CHASSIS_NUM + 1) = cfNone
   mCGridEX.ColumnFormat(CONST_ENGINE_CUR_NUM + 1) = cfNone
   mCGridEX.ColumnFormat(CONST_EQ_STATUS_LOST + 1) = cfNone
   mCGridEX.ColumnFormat(CONST_EQ_IND_DATE + 1) = cfNone
   mCGridEX.ColumnFormat(CONST_FLAG_OPINION_KEEP + 1) = cfNone
   mCGridEX.ColumnFormat(CONST_FLAG_OPINION_SALE + 1) = cfNone
   mCGridEX.ColumnFormat(CONST_FLAG_OPINION_TRANSFER + 1) = cfNone
   mCGridEX.ColumnFormat(CONST_METER + 1) = cfNone

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True

   mCGridEX.Prompt_Add (CONST_EQ_IND_ID + 1)
   mCGridEX.Prompt_Add (CONST_EQ_IND_DATE + 1)
   mCGridEX.Prompt_Add (CONST_FLAG_OPINION_KEEP + 1)
   mCGridEX.Prompt_Add (CONST_FLAG_OPINION_SALE + 1)
   mCGridEX.Prompt_Add (CONST_FLAG_OPINION_TRANSFER + 1)
   mCGridEX.Prompt_Add (CONST_METER + 1)
   mCGridEX.Prompt_Add (CONST_REMARK + 1)


   GridData.AllowEdit = True
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SetButton(p_iActMode As Enum_ScrMode)
On Error GoTo ErrHandle
Dim obj As control

   Select Case p_iActMode
      Case Initial
         'Textbox
         For Each obj In Me

            If TypeOf obj Is GridEx Then
               obj.enabled = True
            End If
            If TypeOf obj Is ComboSelect Then
               'obj.Enabled = False
               obj.Locked = True
            End If
            If TypeOf obj Is MaskEdBox Then
               obj.enabled = False
               cmdDate(obj.Index).enabled = False
            End If
            If TypeOf obj Is SmartTextBox Then
               obj.Locked = True
            End If
         Next obj
         txtYear.enabled = False
         cmdEquipmentAdd.enabled = False
         cmdEquipmentDelete.enabled = False
         txtYear.Locked = True
         txtDocNo.Locked = False
         txtYear.enabled = False
         txtDocNo.enabled = True
         cmdDoc.enabled = cBoolTag(cmdDoc.tag)
         cmdFlag.enabled = False
         cmdFlag.Visible = True
         cmdNoFlag.Visible = False
      Case Add
         
         For Each obj In Me
            If TypeOf obj Is GridEx Then
               obj.enabled = True
            End If
            If TypeOf obj Is ComboSelect Then
               obj.enabled = True
               obj.Locked = False
            End If
            If TypeOf obj Is MaskEdBox Then
               obj.enabled = True
               cmdDate(obj.Index).enabled = True
            End If
            If TypeOf obj Is SmartTextBox And obj.Name <> txtAuditNo.Name Then
               obj.Locked = False
            End If
            
         Next obj
         txtYear.Locked = False
         txtDocNo.Locked = False
         cmdDoc.enabled = False
         txtYear.enabled = True
         txtDocNo.enabled = True
         cmdEquipmentAdd.enabled = True
         cmdEquipmentDelete.enabled = True
         
      Case edit
         
         For Each obj In Me
            If TypeOf obj Is GridEx Then
               obj.enabled = True
            End If
            If TypeOf obj Is ComboSelect Then
               obj.enabled = True
               obj.Locked = False
            End If
            If TypeOf obj Is MaskEdBox Then
               obj.enabled = True
               cmdDate(obj.Index).enabled = True
            End If
            
            If TypeOf obj Is SmartTextBox And obj.Name <> txtAuditNo.Name And obj.Name <> txtDocNo.Name Then
               obj.Locked = False
            End If
            
            
         Next obj
         
         
         cmdEquipmentAdd.enabled = True
         cmdEquipmentDelete.enabled = True
         cmdDoc.enabled = False
         cmdNoFlag.Visible = False
         txtDocNo.Locked = True
         txtYear.Locked = True
         txtYear.enabled = False
         mskDate(CD_DOC_DATE).enabled = False
         cmdDate(CD_DOC_DATE).enabled = False

      Case Ready
         For Each obj In Me

            If TypeOf obj Is SmartTextBox And obj.Name <> txtDocNo.Name And obj.Name <> txtAuditNo.Name Then
               obj.Locked = True
            End If
            If TypeOf obj Is GridEx Then
               obj.enabled = True
            End If
            If TypeOf obj Is ComboSelect Then
             '  obj.Enabled = False
               obj.Locked = True
            End If
            If TypeOf obj Is MaskEdBox Then
               obj.enabled = False
               cmdDate(obj.Index).enabled = False
            End If
            
         Next obj
      '   txtYear.Locked = True
       '  txtDocNo.Locked = False
       '  txtYear.enabled = False
         txtDocNo.enabled = True
         cmdEquipmentAdd.enabled = False
         cmdEquipmentDelete.enabled = False
         

         cmdDoc.enabled = cBoolTag(cmdDoc.tag)
   End Select
   txtCreateDate.enabled = False
   txtCreateUser.enabled = False
   txtUpdateDate.enabled = False
   txtUpdateUser.enabled = False
   Call chkStatus
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButton")
   Err.Raise gErrhandler.LastErrNo, "SetButton", gErrhandler.LastErrMsg
End Sub
Private Sub chkStatus()
On Error GoTo ErrHandle

   If mUPD_EQUIP_STATUS = "N" Then ' ยังไม่อนุมัติ
      cmdFlag.Visible = True And (iMode = Ready)
      cmdFlag.enabled = True And (iMode = Ready) And cBoolTag(cmdFlag.tag)
      cmdNoFlag.Visible = False
   ElseIf mUPD_EQUIP_STATUS = "Y" Then 'อนุมัติแล้ว
      cmdFlag.Visible = False
      cmdNoFlag.Visible = True And (iMode = Ready)
      cmdNoFlag.enabled = True And (iMode = Ready) And cBoolTag(cmdNoFlag.tag)
      cmdEdit.enabled = False
      cmdDelete.enabled = False
   Else
      cmdFlag.enabled = False
      cmdFlag.Visible = False
      cmdNoFlag.Visible = False
      cmdNoFlag.enabled = False
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChkStatus")
   Err.Raise gErrhandler.LastErrNo, "ChkStatus", gErrhandler.LastErrMsg
End Sub
Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control

   For Each obj In Me
      If (TypeOf obj Is SmartTextBox) And obj.Name <> txtDocNo.Name Then
         obj.Text = ""
      End If
      If (TypeOf obj Is ComboSelect) Then
         obj.TextClear
      End If
      If (TypeOf obj Is MaskEdBox) Then
         If obj.Name = mskDate(0).Name Then
            obj.Text = gConstMskDate
         End If
      End If
   Next obj
   mCArray.Clear
   mCGridEX.Rebind
   
   mAUDIT_ID = ""
   mUPD_EQUIP_STATUS = ""
   
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
ValidateData = False
   
   If Trim$(txtDocNo.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblDoc.Caption, "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtDocNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(CD_DOC_DATE).Text, True, , "เมื่อวันที่ ", , False) Then
      mLock.UnlockUI
      mskDate(CD_DOC_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If

   If Trim$(txtYear.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblYear.Caption, "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   
ValidateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function


Private Function ValidateDetail() As Boolean
On Error GoTo ErrHandle
Dim i As Long
ValidateDetail = False
Dim cls As clsValidateCboOfficer
Set cls = New clsValidateCboOfficer

   Call cls.AddCombo(cboComm1Name)
   Call cls.AddCombo(cboComm2Name)
   Call cls.AddCombo(cboComm3Name)
   If mCArray.ItemCount <= 0 Then
      MsgBox "กรุณาระบุข้อมูลรายละเอียดการตรวจสอบสภาพเครื่องจักรกลระหว่างปี อย่างน้อย 1 รายการ", vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      cmdEquipmentAdd.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not Validate_Date(mskDate(CD_DETAIL_START_DATE).Text, False, , "ทำการตรวจสอบวันที่", , False) Then
      mLock.UnlockUI
      mskDate(CD_DETAIL_START_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(CD_DETAIL_END_DATE).Text, False, , "เสร็จวันที่", , False) Then
      mLock.UnlockUI
      mskDate(CD_DETAIL_END_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateDateFromTo(mskDate(CD_DETAIL_START_DATE).Text, mskDate(CD_DETAIL_END_DATE).Text, "ทำการตรวจสอบวันที่", "เสร็จวันที่", False) Then
      mLock.UnlockUI
      mskDate(CD_DETAIL_START_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   For i = 1 To mCArray.ItemCount
      If mCArray.data(i, CONST_EQ_IND_DATE) <> "" And Len(mCArray.data(i, CONST_EQ_IND_DATE)) <> 10 Then
         Call GetResMsg(0, GetMsg(Invalid_Data, " วันที่ตรวจสภาพ "), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         GridData.SetFocus
         GridData.row = i
         GridData.COL = (CONST_EQ_IND_DATE + 1)
         GoTo BEFORE_EXIT
      End If
      If Not Validate_Date(mCArray.data(i, CONST_EQ_IND_DATE), False, , "วันที่ตรวจสภาพ") Then
         mLock.UnlockUI
         GridData.SetFocus
         GridData.row = i
         GridData.COL = (CONST_EQ_IND_DATE + 1)
         GoTo BEFORE_EXIT
      End If
      
      If mCArray.data(i, CONST_METER) <> "" And Not IsNumeric(mCArray.data(i, CONST_METER)) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, " มิเตอร์ "), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         GridData.SetFocus
         GridData.row = i
         GridData.COL = (CONST_METER + 1)
         GoTo BEFORE_EXIT
      End If
      
      If Len(mCArray.data(i, CONST_REMARK)) > 250 Then
         Call MsgBox(" ข้อมูล หมายเหตุ เกิน 250 ตัวอักษร กรุณาระบุใหม่ ", vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         GridData.SetFocus
         GridData.row = i
         GridData.COL = (CONST_REMARK + 1)
         GoTo BEFORE_EXIT
      End If
      
   Next i
   
   If Not cls.Validate Then GoTo BEFORE_EXIT

ValidateDetail = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateDetail")
   Err.Raise gErrhandler.LastErrNo, "ValidateDetail", gErrhandler.LastErrMsg
End Function
Private Function ValidateDupDoh(ByVal DOHID As String, ByRef Index As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
ValidateDupDoh = False
 
   For i = 0 To mCArray.ItemCount
     If mCArray(i, CONST_DOH_ID) = DOHID Then GoTo BEFORE_EXIT
   Next i

   ValidateDupDoh = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateDupDoh")
   Err.Raise gErrhandler.LastErrNo, "ValidateDupDoh", gErrhandler.LastErrMsg
End Function
Private Function InsertData() As Boolean
On Error GoTo ErrHandle
InsertData = False
Dim pSASD As Long
Dim rcode As Long
Dim sData As String


   pSASD = gSaSc.SASDAlloc

   'Input Data
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "E1_InsEquipAuditBetween", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
InsertData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InsertData")
   Err.Raise gErrhandler.LastErrNo, "InsertData", gErrhandler.LastErrMsg
End Function
Private Function UpdateData() As Boolean
On Error GoTo ErrHandle
UpdateData = False
Dim pSASD As Long
Dim rcode As Long
Dim sData As String

   pSASD = gSaSc.SASDAlloc

   'Input Data
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   
   'If Not SASDAddVar(gSaSc, pSASD, "AUDIT_ID", mAUDIT_ID) Then GoTo BEFORE_EXIT
   

   If Not CallService(gSaSc, "E1_UpdEquipAuditBetween", pSASD, rcode, CALL_SERVICE_TIMEOUT, edit_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT
   

UpdateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UpdateData")
   Err.Raise gErrhandler.LastErrNo, "UpdateData", gErrhandler.LastErrMsg
End Function
Private Function AddVar(ByVal pSASD As Long) As Boolean
On Error GoTo ErrHandle
Dim sDocNo As String
Dim sdocDate As String
Dim sBudgetYear As String
Dim sAuditStartDate As String
Dim sAuditEndDate As String
Dim sComm1Name As String
Dim sComm1Pos As String
Dim sComm2Name As String
Dim sComm2Pos As String
Dim sComm3Name As String
Dim sComm3Pos As String
Dim sIN_DOH_ID As String
Dim sIN_CHASSIS_NUM As String
Dim sIN_ENGINE_CUR_NUM As String
Dim sIN_ENGINE_NUM As String
Dim sIN_EQ_STATUS As String
Dim sIN_RENT_LATEST_DATE As String
Dim sIN_EQ_IND_ID As String
Dim sIN_EQ_IND_DATE As String
Dim sIN_OLD_EQ_IND_ID As String
Dim sIN_OLD_EQ_IND_DATE As String
Dim sIN_JN2_DOC_DATE As String
Dim sIN_FLAG_OPION As String
Dim sIN_METER As String
Dim sIN_REMARK As String
Dim sIN_FLAG_LOST As String


Dim i As Long: Dim sROWS As Long
AddVar = False
   
   sDocNo = Trim$(txtDocNo.Text)
   sdocDate = DateDMY2YMD(Trim$(mskDate(CD_DOC_DATE).Text))
   sBudgetYear = Trim$(txtYear.Text)
   sAuditStartDate = Trim$(mskDate(CD_DETAIL_START_DATE).Text)
   If sAuditStartDate <> gConstMskDate Then
      sAuditStartDate = DateDMY2YMD(sAuditStartDate)
   Else
      sAuditStartDate = ""
   End If
   sAuditEndDate = Trim$(mskDate(CD_DETAIL_END_DATE).Text)
   
   If sAuditEndDate <> gConstMskDate Then
      sAuditEndDate = DateDMY2YMD(sAuditEndDate)
   Else
      sAuditEndDate = ""
   End If
   
   sComm1Name = Trim$(cboComm1Name.Text)
   sComm1Pos = Trim$(txtComm1Pos.Text)
   sComm2Name = Trim$(cboComm2Name.Text)
   sComm2Pos = Trim$(txtComm2Pos.Text)
   sComm3Name = Trim$(cboComm3Name.Text)
   sComm3Pos = Trim$(txtComm3Pos.Text)
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT


     
   If Not SASDAddVar(gSaSc, pSASD, "AUDIT_NO", txtAuditNo.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "AUDIT_ID", mAUDIT_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "AUDIT_TYPE", "B") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "COMM1_NAME", sComm1Name) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "COMM1_POS", sComm1Pos) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "COMM2_NAME", sComm2Name) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "COMM2_POS", sComm2Pos) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "COMM3_NAME", sComm3Name) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "COMM3_POS", sComm3Pos) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "AUDIT_DATE_FROM", sAuditStartDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "AUDIT_DATE_TO", sAuditEndDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE", sdocDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", sDocNo) Then GoTo BEFORE_EXIT


   sROWS = 0
   For i = 1 To mCArray.ItemCount
      
      sIN_DOH_ID = mCArray(i, CONST_DOH_ID)
      sIN_CHASSIS_NUM = mCArray(i, CONST_CHASSIS_NUM)
      sIN_ENGINE_CUR_NUM = mCArray(i, CONST_ENGINE_CUR_NUM)
      sIN_EQ_STATUS = mCArray(i, CONST_EQ_STATUS)
      sIN_RENT_LATEST_DATE = mCArray(i, CONST_RENT_LATEST_DATE)
      If sIN_RENT_LATEST_DATE <> "" Then
         sIN_RENT_LATEST_DATE = DateDMY2YMD(sIN_RENT_LATEST_DATE)
      End If
      sIN_EQ_IND_ID = mCArray(i, CONST_EQ_IND_ID)
      sIN_EQ_IND_DATE = mCArray(i, CONST_EQ_IND_DATE)
      If sIN_EQ_IND_DATE <> "" Then
         sIN_EQ_IND_DATE = DateDMY2YMD(sIN_EQ_IND_DATE)
      End If
      sIN_OLD_EQ_IND_ID = mCArray(i, CONST_OLD_EQ_IND_ID)
      sIN_OLD_EQ_IND_DATE = mCArray(i, CONST_EQ_IND_DATE)
      If sIN_OLD_EQ_IND_DATE <> "" Then
         sIN_OLD_EQ_IND_DATE = DateDMY2YMD(sIN_OLD_EQ_IND_DATE)
      End If
      sIN_ENGINE_NUM = mCArray(i, CONST_ENGINE_NUM)
      sIN_FLAG_LOST = gSTATUS_CANCEL
      If mCArray(i, CONST_FLAG_OPINION_KEEP) <> "" And mCArray(i, CONST_FLAG_OPINION_KEEP) <> "0" Then
         sIN_FLAG_OPION = "1"
      ElseIf mCArray(i, CONST_FLAG_OPINION_SALE) <> "" And mCArray(i, CONST_FLAG_OPINION_SALE) <> "0" Then
         sIN_FLAG_OPION = "2"
      ElseIf mCArray(i, CONST_FLAG_OPINION_TRANSFER) <> "" And mCArray(i, CONST_FLAG_OPINION_TRANSFER) <> "0" Then
         sIN_FLAG_OPION = "3"
      Else
         sIN_FLAG_OPION = ""
      End If
      sIN_METER = mCArray(i, CONST_METER)
      sIN_REMARK = mCArray(i, CONST_REMARK)

      
      If Not SASDAddVar_Array(gSaSc, pSASD, "DOH_ID", sIN_DOH_ID, sROWS) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "CHASSIS_NUM", sIN_CHASSIS_NUM, sROWS) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "ENGINE_NUM", sIN_ENGINE_NUM, sROWS) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "ENGINE_CUR_NUM", sIN_ENGINE_CUR_NUM, sROWS) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "EQ_STATUS", sIN_EQ_STATUS, sROWS) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "RENT_LATEST_DATE", sIN_RENT_LATEST_DATE, sROWS) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "EQ_IND_ID", sIN_EQ_IND_ID, sROWS) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "EQ_IND_DATE", sIN_EQ_IND_DATE, sROWS) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "OLD_EQ_IND_ID", sIN_OLD_EQ_IND_ID, sROWS) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "OLD_EQ_IND_DATE", sIN_OLD_EQ_IND_DATE, sROWS) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "JN2_DOC_DATE", sIN_JN2_DOC_DATE, sROWS) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "FLAG_LOST", sIN_FLAG_LOST, sROWS) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "FLAG_OPINION", sIN_FLAG_OPION, sROWS) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "METER", sIN_METER, sROWS) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "REMARK", sIN_REMARK, sROWS) Then GoTo BEFORE_EXIT

      sROWS = sROWS + 1
   Next i
   
   If Not SASDAddVar(gSaSc, pSASD, "RECORD_COUNT_N", sROWS) Then GoTo BEFORE_EXIT

   
AddVar = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVar")
   Err.Raise gErrhandler.LastErrNo, "AddVar", gErrhandler.LastErrMsg
End Function


Private Function Validate_Date2(ByRef pData As String, ByRef pCaption As String) As Boolean
On Error GoTo ErrHandle

Dim lYear As Long
Dim lMonth As Long
Dim lDay As Long

   Validate_Date2 = False
   
   pData = Trim$(pData)
   If InStr(pData, "") = 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, pCaption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If

   If InStr(pData, "/") = 0 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, pCaption, " [DD/MM/YYYY พ.ศ.]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   lYear = val(Right$(pData, 4))
   lMonth = val(Mid(pData, 4, 2))
   lDay = val(Left$(pData, 2))
   
   If val(lDay) > 31 Or val(lMonth) > 12 Or val(lYear) < val(gConstYearLimit) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, pCaption, " [DD/MM/YYYY พ.ศ. ไม่น้อยกว่า 2400]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   pData = Format$(lDay, "00") & "/" & Format$(lMonth, "00") & "/" & Format$(lYear - 543, "0000")
   
   If Not Validate_Date(pData) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, pCaption, " [DD/MM/YYYY พ.ศ.]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   Validate_Date2 = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Date2")
   Err.Raise gErrhandler.LastErrNo, "Validate_Date2", gErrhandler.LastErrMsg
End Function




Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set frmEMSS149 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub GridData_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Dim statusName As String
Dim sRow As Long
   sRow = GridData.row
   
   
   
   If mCArray.data(sRow, CONST_EQ_STATUS) = gEqStatus.Disposal Or mCArray.data(sRow, CONST_EQ_STATUS) = gEqStatus.Wait_Disposal Then
      mCArray.data(sRow, CONST_EQ_STATUS_LOST) = Check_False
      GridData.value(CONST_EQ_STATUS_LOST + 1) = Check_False
      
      If mCArray.data(sRow, CONST_EQ_STATUS) = gEqStatus.Disposal Then
         statusName = gEqStatus.DisposalName
      ElseIf mCArray.data(sRow, CONST_EQ_STATUS) = gEqStatus.Wait_Disposal Then
         statusName = gEqStatus.Wait_DisposalName
      ElseIf mCArray.data(sRow, CONST_EQ_STATUS) = gEqStatus.Transfer Then
         statusName = gEqStatus.TransferName
      End If
      GridData.value(CONST_FLAG_OPINION_KEEP + 1) = Check_False: mCArray.data(sRow, CONST_FLAG_OPINION_KEEP) = Check_False
      GridData.value(CONST_FLAG_OPINION_SALE + 1) = Check_False: mCArray.data(sRow, CONST_FLAG_OPINION_SALE) = Check_False
      GridData.value(CONST_FLAG_OPINION_TRANSFER + 1) = Check_False: mCArray.data(sRow, CONST_FLAG_OPINION_TRANSFER) = Check_False
      Call mCGridEX.RefreshRowIndex(GridData.row)
      Call GetResMsg(0, "เครื่องจักรกลอยู่ในสถานะ" & statusName & "ไม่สามารถแปลี่ยนได้", , vbExclamation, MSG_TITLE_EXCLAMATION)
      GridData.row = sRow
      mLock.UnlockUI: GridData.SetFocus
      GoTo BEFORE_EXIT
   End If



   If mCArray.data(sRow, CONST_EQ_STATUS) = gEqStatus.Rent Then
      mCArray.data(sRow, CONST_EQ_STATUS_LOST) = Check_False
      GridData.value(CONST_EQ_STATUS_LOST + 1) = Check_False
      Call mCGridEX.RefreshRowIndex(GridData.row)
      Call GetResMsg(0, "เครื่องจักรกลอยู่ในสถานะ" & gEqStatus.RentName & "ไม่สามารถแปลี่ยนสถานะได้", , vbExclamation, MSG_TITLE_EXCLAMATION)
      GridData.row = sRow
      mLock.UnlockUI: GridData.SetFocus
      GridData.value(GridData.COL) = Check_False
'   ElseIf mCArray.data(sRow, CONST_EQ_STATUS) = gEqStatus.Lock Then
'      mCArray.data(sRow, CONST_EQ_STATUS_LOST) = Check_False
'      GridData.value(CONST_EQ_STATUS_LOST + 1) = Check_False
'      Call mCGridEx.RefreshRowIndex(GridData.row)
'      Call GetResMsg(0, "เครื่องจักรกลอยู่ในสถานะ" & gEqStatus.LockName & "ไม่สามารถแปลี่ยนสถานะได้", , vbExclamation, MSG_TITLE_EXCLAMATION)
'      GridData.row = sRow
'      mLock.UnlockUI: GridData.SetFocus
'      GridData.value(GridData.COL) = Check_False
   End If
      
   If GridData.COL = CONST_FLAG_OPINION_KEEP + 1 And GridData.value(CONST_FLAG_OPINION_KEEP + 1) <> "" And GridData.value(CONST_FLAG_OPINION_KEEP + 1) <> "0" Then
      
      GridData.value(CONST_FLAG_OPINION_KEEP + 1) = Check_True
      GridData.value(CONST_FLAG_OPINION_SALE + 1) = Check_False
      GridData.value(CONST_FLAG_OPINION_TRANSFER + 1) = Check_False
      
   ElseIf GridData.COL = CONST_FLAG_OPINION_SALE + 1 And GridData.value(CONST_FLAG_OPINION_SALE + 1) <> "" And GridData.value(CONST_FLAG_OPINION_SALE + 1) <> "0" Then
      
      GridData.value(CONST_FLAG_OPINION_SALE + 1) = Check_True
      GridData.value(CONST_FLAG_OPINION_KEEP + 1) = Check_False
      GridData.value(CONST_FLAG_OPINION_TRANSFER + 1) = Check_False
      
   ElseIf GridData.COL = CONST_FLAG_OPINION_TRANSFER + 1 And GridData.value(CONST_FLAG_OPINION_TRANSFER + 1) <> "" And GridData.value(CONST_FLAG_OPINION_TRANSFER + 1) <> "0" Then
      
      GridData.value(CONST_FLAG_OPINION_TRANSFER + 1) = Check_True
      GridData.value(CONST_FLAG_OPINION_SALE + 1) = Check_False
      GridData.value(CONST_FLAG_OPINION_KEEP + 1) = Check_False
      
   End If

      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "GridData_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub GridData_ColButtonClick(ByVal ColIndex As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim sData As String
   sData = GridData.value(CONST_EQ_IND_DATE + 1)
   If ColIndex = CONST_EQ_IND_DATE + 1 Then
      GridData.value(CONST_EQ_IND_DATE + 1) = GetCalendarDate_Grid(sData)
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "GridData_ColButtonClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function GetCalendarDate_Grid(pmskdate As String) As String
On Error GoTo ErrHandle
   Dim oldDate As String
   Dim newDate As String

   oldDate = pmskdate
   If InStr(1, oldDate, "_") > 0 Or oldDate = "" Then
      oldDate = ""
   Else
      If Not Validate_Date(oldDate, True, , , False, False) Then
         oldDate = ""
      Else
         oldDate = BC2EngDate(oldDate) 'Convert to Eng date
      End If
   End If
   newDate = GetCalendarDate(oldDate)
   If newDate = "" Or InStr(1, newDate, "_") > 0 Then
      newDate = ""
   Else
      newDate = BCDate(newDate)  'Convert to Thai date
   End If
   GetCalendarDate_Grid = newDate
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClickCalendar")
   Err.Raise gErrhandler.LastErrNo, "ClickCalendar", gErrhandler.LastErrMsg
End Function


Private Sub GridData_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If GridData.COL <> CONST_METER + 1 Then GoTo BEFORE_EXIT
   
   If (KeyAscii < Asc("0") Or KeyAscii > Asc("9")) And KeyAscii <> 8 Then
      KeyAscii = 0
      GoTo BEFORE_EXIT
   End If
   If Len(GridData.value(CONST_METER + 1)) >= 9 And KeyAscii <> 8 Then
      KeyAscii = 0
      GoTo BEFORE_EXIT
   End If
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridData_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_GotFocus(Index As Integer)
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(mskDate(Index))
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtDocNo_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If iMode <> Ready Then GoTo BEFORE_EXIT
   Call ClearField
   mCArray.Clear
   mCGridEX.Rebind
   
   iMode = Initial
   Call SetMode(Me, iMode)
   Call SetButton(iMode)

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

Private Sub txtDocNo_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> 13 Or iMode = Add Or iMode = edit Then GoTo BEFORE_EXIT
   If Not CheckKeyPress_Permission(cmdSearch.tag, KeyAscii) Then GoTo BEFORE_EXIT
   If Trim$(txtDocNo.Text) = "" Then GoTo BEFORE_EXIT
   If Not LoadData Then GoTo BEFORE_EXIT
  
   
   iMode = Ready
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   Call EnableGrid(False)
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim cls As clsPipeData
Dim sAuditDateFrom As String
Dim sAuditDateTo As String
Dim sOption As String
Dim errCode As Long
   LoadData = False
   mCArray.Clear
   
   pSASD = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", Trim$(txtDocNo.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   
  
   If Not CallService(gSaSc, "E1_GetEquipAuditBetween", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, errCode, , , "เลขที่จัดทำ") Then GoTo BEFORE_EXIT
   

   
   sData = SASDGetValue(gSaSc, rcode, "ROW_COUNT")
   RowCount = val(sData)
   
      
      
   mAUDIT_ID = SASDGetValue(gSaSc, rcode, "AUDIT_ID")
   txtYear.Text = SASDGetValue(gSaSc, rcode, "BUDGET_YEAR")
   Org_ID = SASDGetValue(gSaSc, rcode, "ORG_ID")
   '= SASDGetValue(gSaSc, rcode, "ORG_CODE")
   ' = SASDGetValue(gSaSc, rcode, "OWNER_ORG_NAME")
   txtAuditNo.Text = SASDGetValue(gSaSc, rcode, "AUDIT_NO")
   ' = SASDGetValue(gSaSc, rcode, "AUDIT_TYPE")
   txtDocNo.Text = SASDGetValue(gSaSc, rcode, "DOC_NO")
   mOldDocNo = txtDocNo.Text
   mskDate(CD_DOC_DATE).Text = ThaiDate(SASDGetValue(gSaSc, rcode, "DOC_DATE"))
   sAuditDateFrom = SASDGetValue(gSaSc, rcode, "AUDIT_DATE_FROM")
   If sAuditDateFrom <> "" Then mskDate(CD_DETAIL_START_DATE).Text = ThaiDate(sAuditDateFrom)
   
   sAuditDateTo = SASDGetValue(gSaSc, rcode, "AUDIT_DATE_TO")
   If sAuditDateTo <> "" Then mskDate(CD_DETAIL_END_DATE).Text = ThaiDate(sAuditDateTo)
   cboComm1Name.TextStamp (SASDGetValue(gSaSc, rcode, "COMM1_NAME"))
   txtComm1Pos.Text = SASDGetValue(gSaSc, rcode, "COMM1_POS")
   cboComm2Name.TextStamp (SASDGetValue(gSaSc, rcode, "COMM2_NAME"))
   txtComm2Pos.Text = SASDGetValue(gSaSc, rcode, "COMM2_POS")
   cboComm3Name.TextStamp (SASDGetValue(gSaSc, rcode, "COMM3_NAME"))
   txtComm3Pos.Text = SASDGetValue(gSaSc, rcode, "COMM3_POS")
   mUPD_EQUIP_STATUS = SASDGetValue(gSaSc, rcode, "UPD_EQUIP_STATUS")
   
   
   createDateTime = SASDGetValue(gSaSc, rcode, "CREATE_DATETIME")
   
   txtCreateUser.Text = SASDGetValue(gSaSc, rcode, "CREATE_USER")
   txtUpdateUser.Text = SASDGetValue(gSaSc, rcode, "UPDATE_USER")
   txtCreateDate.Text = UserDateToThai(createDateTime)
   txtUpdateDate.Text = UserDateToThai(SASDGetValue(gSaSc, rcode, "UPDATE_DATETIME"))

   
   If RowCount <= 0 Then GoTo BEFORE_EXIT
   ReDim pData(CONST_COL_COUNT - 1) As String
   
   Set cls = New clsPipeData
   If Not cls.init(gSaSc, ColumnPipe, RowCount, CONST_COL_COUNT, rcode) Then GoTo BEFORE_EXIT

   Call cls.SetValue(CONST_DOH_ID, "DOH_ID")
   Call cls.SetValue(CONST_DOH_NO, "DOH_NO")
'   Call cls.SetValue(CONST_, "ORG_NAME")
   Call cls.SetValue(CONST_CHASSIS_NUM, "CHASSIS_NUM")
   Call cls.SetValue(CONST_ENGINE_NUM, "ENGINE_NUM")
   Call cls.SetValue(CONST_ENGINE_CUR_NUM, "ENGINE_CUR_NUM")
   Call cls.SetValue(CONST_EQ_STATUS, "EQ_STATUS")
   Call cls.SetValue(CONST_EQ_STATUS_NAME, "EQ_STATUS_NAME")
   Call cls.SetValue(CONST_RENT_LATEST_DATE, "RENT_LATEST_DATE")
   Call cls.SetValue(CONST_EQ_IND_ID, "EQ_IND_ID")
   Call cls.SetValue(CONST_OLD_EQ_IND_ID, "OLD_EQ_IND_ID")
   Call cls.SetValue(CONST_OLD_EQ_IND_DATE, "OLD_IND_DESC")
   Call cls.SetValue(CONST_EQ_IND_DATE, "EQ_IND_DATE")
   Call cls.SetValue(CONST_OLD_EQ_IND_DATE, "OLD_EQ_IND_DATE")
   Call cls.SetValue(CONST_JN2_DOC_DATE, "JN2_DOC_DATE")
   Call cls.SetValue(CONST_FLAG_OPTION, "FLAG_OPINION")
   Call cls.SetValue(CONST_METER, "METER")
   Call cls.SetValue(CONST_REMARK, "REMARK")
   
   For i = 1 To RowCount
      pData(CONST_COUNT) = i
      pData(CONST_AUDIT_ID) = cls.GetValue(CONST_AUDIT_ID)
      pData(CONST_DOH_NO) = Format_Machine(cls.GetValue(CONST_DOH_NO))
      pData(CONST_DOH_ID) = cls.GetValue(CONST_DOH_ID)
      pData(CONST_ENGINE_NUM) = cls.GetValue(CONST_ENGINE_NUM)

      pData(CONST_EQ_STATUS) = cls.GetValue(CONST_EQ_STATUS)

      pData(CONST_CHASSIS_NUM) = cls.GetValue(CONST_CHASSIS_NUM)
      pData(CONST_ENGINE_CUR_NUM) = cls.GetValue(CONST_ENGINE_CUR_NUM)
      pData(CONST_EQ_STATUS_NAME) = cls.GetValue(CONST_EQ_STATUS_NAME)
      
      sOption = cls.GetValue(CONST_FLAG_OPTION)

      Select Case sOption
         Case "1" 'ควรเก็บ
            pData(CONST_FLAG_OPINION_KEEP) = Check_True
            pData(CONST_FLAG_OPINION_SALE) = Check_False
            pData(CONST_FLAG_OPINION_TRANSFER) = Check_False
         Case "2" 'ควรจำหน่าย
            pData(CONST_FLAG_OPINION_KEEP) = Check_False
            pData(CONST_FLAG_OPINION_SALE) = Check_True
            pData(CONST_FLAG_OPINION_TRANSFER) = Check_False
         Case "3" 'ควรโอน
            pData(CONST_FLAG_OPINION_KEEP) = Check_False
            pData(CONST_FLAG_OPINION_SALE) = Check_False
            pData(CONST_FLAG_OPINION_TRANSFER) = Check_True
         Case Else
            pData(CONST_FLAG_OPINION_KEEP) = Check_False
            pData(CONST_FLAG_OPINION_SALE) = Check_False
            pData(CONST_FLAG_OPINION_TRANSFER) = Check_False
      End Select
      pData(CONST_EQ_STATUS_LOST) = cls.GetValue(CONST_EQ_STATUS_LOST)
      pData(CONST_RENT_LATEST_DATE) = ThaiDate(cls.GetValue(CONST_RENT_LATEST_DATE))
      pData(CONST_EQ_IND_ID) = cls.GetValue(CONST_EQ_IND_ID)
      pData(CONST_EQ_IND_DATE) = ThaiDate(cls.GetValue(CONST_EQ_IND_DATE))
      pData(CONST_METER) = cls.GetValue(CONST_METER)
      pData(CONST_REMARK) = cls.GetValue(CONST_REMARK)

      pData(CONST_AUDIT_ID) = cls.GetValue(CONST_AUDIT_ID)
      pData(CONST_DISPOSAL_DATE) = cls.GetValue(CONST_DISPOSAL_DATE)
      pData(CONST_SYSDATE) = cls.GetValue(CONST_SYSDATE)
      pData(CONST_RECEIPT_DATE) = cls.GetValue(CONST_RECEIPT_DATE)
      
      pData(CONST_OLD_EQ_IND_DATE) = pData(CONST_EQ_IND_DATE)
      pData(CONST_OLD_EQ_IND_ID) = pData(CONST_EQ_IND_ID)
      mCArray.Add pData
   Next i
   
   mCGridEX.Rebind

   LoadData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub MycmdFlag_Click()
On Error GoTo ErrHandle
Dim sDetail As String
   
   
   sDetail = Replace(TITLE_NAME, "ข้อมูล", "")

   If MsgBox(GetMsg(state_Data_Confirm, "อนุมัติ", sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   
   If Not Validate_Date(mskDate(CD_DETAIL_START_DATE).Text, True, , "ทำการตรวจสอบวันที่", , False) Then
      mLock.UnlockUI
      If mskDate(CD_DETAIL_START_DATE).enabled Then mskDate(CD_DETAIL_START_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(CD_DETAIL_END_DATE).Text, True, , "เสร็จวันที่", , False) Then
      mLock.UnlockUI
      If mskDate(CD_DETAIL_END_DATE).enabled Then mskDate(CD_DETAIL_END_DATE).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboComm1Name.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ผู้ตรวจเครื่องจักรกล", "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboComm1Name.enabled Then cboComm1Name.SetFocus
      GoTo BEFORE_EXIT
   End If
   If cboComm2Name.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ผู้ตรวจเครื่องจักรกล", "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboComm2Name.enabled Then cboComm2Name.SetFocus
      GoTo BEFORE_EXIT
   End If
   If cboComm3Name.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ผู้ตรวจเครื่องจักรกล", "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboComm3Name.enabled Then cboComm3Name.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboComm1Name.Text = cboComm2Name.Text Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, "ผู้ตรวจเครื่องจักรกล", "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboComm2Name.enabled Then cboComm2Name.SetFocus
      GoTo BEFORE_EXIT
   End If
   If cboComm1Name.Text = cboComm3Name.Text Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, "ผู้ตรวจเครื่องจักรกล", "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboComm3Name.enabled Then cboComm3Name.SetFocus
      GoTo BEFORE_EXIT
   End If
   If cboComm2Name.Text = cboComm3Name.Text Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, "ผู้ตรวจเครื่องจักรกล", "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboComm3Name.enabled Then cboComm3Name.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If txtComm1Pos.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่ง ผู้ตรวจเครื่องจักรกล", "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtComm1Pos.enabled Then txtComm1Pos.SetFocus
      GoTo BEFORE_EXIT
   End If
   If txtComm2Pos.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่ง ผู้ตรวจเครื่องจักรกล", "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtComm2Pos.enabled Then txtComm2Pos.SetFocus
      GoTo BEFORE_EXIT
   End If
   If txtComm3Pos.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ตำแหน่ง ผู้ตรวจเครื่องจักรกล", "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtComm3Pos.enabled Then txtComm3Pos.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not E1_ApprEquipAudit Then GoTo BEFORE_EXIT
   Call LoadData
   iMode = Ready
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   Call EnableGrid(False)
   mLock.UnlockUI
   txtDocNo.SetFocus


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MycmdFlag_Click")
   Err.Raise gErrhandler.LastErrNo, "MycmdFlag_Click", gErrhandler.LastErrMsg
End Sub

Private Function E1_ApprEquipAudit() As Boolean
On Error GoTo ErrHandle
Dim sData As String
Dim pSASD As Long
Dim rcode As Long
Dim sAUDIT_ID As String

E1_ApprEquipAudit = False

   sAUDIT_ID = Trim$(mAUDIT_ID)

   pSASD = gSaSc.SASDAlloc

   'Input Data
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "AUDIT_ID", sAUDIT_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", Org_Center) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "CREATE_DATETIME", createDateTime) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "AUDIT_ID", mAUDIT_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "AUDIT_NO", Trim$(txtAuditNo.Text)) Then GoTo BEFORE_EXIT
   'ประจำปี AUDIT_TYPE  = Y
   If Not SASDAddVar(gSaSc, pSASD, "AUDIT_TYPE", "B") Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", Trim$(txtYear.Text)) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "E1_ApprEquipAuditBetween", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION + 100, Run_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT

E1_ApprEquipAudit = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "E1_ApprEquipAudit")
   Err.Raise gErrhandler.LastErrNo, "E1_ApprEquipAudit", gErrhandler.LastErrMsg
End Function


Private Sub MycmdNoFlag_Click()
On Error GoTo ErrHandle
Dim sDetail As String

   sDetail = Replace(TITLE_NAME, "ข้อมูล", "")

   If MsgBox(GetMsg(state_Data_Confirm, "ยกเลิกอนุมัติ", sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   If Not E1_CancelApprEquipAudit Then GoTo BEFORE_EXIT
   Call LoadData
   iMode = Ready
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   Call EnableGrid(False)
   mLock.UnlockUI
   txtDocNo.SetFocus


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MycmdNoFlag_Click")
   Err.Raise gErrhandler.LastErrNo, "MycmdFlag_Click", gErrhandler.LastErrMsg
End Sub


Private Function E1_CancelApprEquipAudit() As Boolean
On Error GoTo ErrHandle
Dim sData As String
Dim pSASD As Long
Dim rcode As Long
Dim sAUDIT_ID As String

E1_CancelApprEquipAudit = False

   sAUDIT_ID = Trim$(mAUDIT_ID)

   pSASD = gSaSc.SASDAlloc

   'Input Data
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "AUDIT_ID", sAUDIT_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CREATE_DATETIME", createDateTime) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "AUDIT_ID", mAUDIT_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "AUDIT_NO", Trim$(txtAuditNo.Text)) Then GoTo BEFORE_EXIT
   'ประจำปี AUDIT_TYPE  = Y
   If Not SASDAddVar(gSaSc, pSASD, "AUDIT_TYPE", "B") Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", Trim$(txtYear.Text)) Then GoTo BEFORE_EXIT
   

   If Not CallService(gSaSc, "E1_CancelApprEquipAuditBetween", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION + 100, Run_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT

E1_CancelApprEquipAudit = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "E1_CancelApprEquipAudit")
   Err.Raise gErrhandler.LastErrNo, "E1_CancelApprEquipAudit", gErrhandler.LastErrMsg
End Function



Private Sub EnableGrid(enabled As Boolean)
On Error GoTo ErrHandle

  If enabled Then
   
      GridData.Columns(CONST_EQ_IND_ID + 1).EditType = jgexEditDropDown
      GridData.Columns(CONST_EQ_IND_DATE + 1).EditType = jgexEditTextBox
      GridData.Columns(CONST_FLAG_OPINION_KEEP + 1).EditType = jgexEditCheckBox
      GridData.Columns(CONST_FLAG_OPINION_SALE + 1).EditType = jgexEditCheckBox
      GridData.Columns(CONST_FLAG_OPINION_TRANSFER + 1).EditType = jgexEditCheckBox
      GridData.Columns(CONST_METER + 1).EditType = jgexEditTextBox
      GridData.Columns(CONST_REMARK + 1).EditType = jgexEditTextBox
      mCGridEX.Prompt_Clear
      mCGridEX.Prompt_Add (CONST_EQ_IND_ID + 1)
      mCGridEX.Prompt_Add (CONST_EQ_IND_DATE + 1)
      mCGridEX.Prompt_Add (CONST_FLAG_OPINION_KEEP + 1)
      mCGridEX.Prompt_Add (CONST_FLAG_OPINION_SALE + 1)
      mCGridEX.Prompt_Add (CONST_FLAG_OPINION_TRANSFER + 1)
      mCGridEX.Prompt_Add (CONST_METER + 1)
      mCGridEX.Prompt_Add (CONST_REMARK + 1)
      mCGridEX.Rebind
   Else
      GridData.Columns(CONST_EQ_IND_ID + 1).EditType = jgexEditNone
      GridData.Columns(CONST_EQ_IND_DATE + 1).EditType = jgexEditNone
      GridData.Columns(CONST_FLAG_OPINION_KEEP + 1).EditType = jgexEditNone
      GridData.Columns(CONST_FLAG_OPINION_SALE + 1).EditType = jgexEditNone
      GridData.Columns(CONST_FLAG_OPINION_TRANSFER + 1).EditType = jgexEditNone
      GridData.Columns(CONST_METER + 1).EditType = jgexEditNone
      GridData.Columns(CONST_REMARK + 1).EditType = jgexEditNone
      mCGridEX.Prompt_Clear
      mCGridEX.Rebind
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EnableGrid")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function SearchClick() As Boolean
On Error GoTo ErrHandle


   Dim frm As frmEMSS149_1
   Set frm = New frmEMSS149_1
   
   
   frm.Show vbModal
   
   
   If frm.Cencel Then GoTo BEFORE_EXIT
   
   txtDocNo.Text = frm.DocNO
   
   If Not LoadData Then GoTo BEFORE_EXIT
   iMode = Ready
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   Call EnableGrid(False)
   
   
BEFORE_EXIT:
   Unload frm
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SearchClick")
   Err.Raise gErrhandler.LastErrNo, "SearchClick", gErrhandler.LastErrMsg
End Function
