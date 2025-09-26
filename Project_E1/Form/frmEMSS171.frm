VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS171 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7995
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   15240
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7995
   ScaleWidth      =   15240
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   8970
      TabIndex        =   19
      Top             =   6720
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.CommandButton cmdSend 
      Caption         =   "ส่งกรมธรรม์"
      Height          =   375
      Left            =   5610
      TabIndex        =   18
      Top             =   6720
      Width           =   1425
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4230
      TabIndex        =   17
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2850
      TabIndex        =   16
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1470
      TabIndex        =   15
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   90
      TabIndex        =   14
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   28
      Top             =   6720
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6675
      Left            =   0
      TabIndex        =   29
      Top             =   -30
      Width           =   11715
      Begin VB.ComboBox cboSendType 
         Height          =   315
         Left            =   1380
         Style           =   2  'Dropdown List
         TabIndex        =   2
         Top             =   570
         Width           =   3195
      End
      Begin VB.Frame Frame5 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   495
         Left            =   135
         TabIndex        =   43
         Top             =   6120
         Width           =   11490
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   600
            TabIndex        =   44
            TabStop         =   0   'False
            Top             =   120
            Width           =   1995
            _ExtentX        =   3519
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
         Begin EMS.SmartTextBox txtCreateDate 
            Height          =   315
            Left            =   3600
            TabIndex        =   45
            TabStop         =   0   'False
            Top             =   120
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            Alignment       =   2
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
         Begin EMS.SmartTextBox txtUpdateUser 
            Height          =   315
            Left            =   6480
            TabIndex        =   46
            TabStop         =   0   'False
            Top             =   120
            Width           =   1995
            _ExtentX        =   3519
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
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9480
            TabIndex        =   47
            TabStop         =   0   'False
            Top             =   120
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            Alignment       =   2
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
         Begin VB.Label lblCreateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ผู้สร้าง"
            Height          =   195
            Left            =   0
            TabIndex        =   51
            Top             =   120
            Width           =   435
         End
         Begin VB.Label lblCreateDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่สร้าง"
            Height          =   195
            Left            =   2880
            TabIndex        =   50
            Top             =   120
            Width           =   645
         End
         Begin VB.Label lblUpdateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ผู้ปรับปรุง"
            Height          =   195
            Left            =   5760
            TabIndex        =   49
            Top             =   120
            Width           =   675
         End
         Begin VB.Label lblUpdateDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่ปรับปรุง"
            Height          =   195
            Left            =   8520
            TabIndex        =   48
            Top             =   120
            Width           =   885
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         Height          =   555
         Left            =   90
         TabIndex        =   42
         Top             =   4590
         Width           =   11535
         Begin VB.CommandButton cmdDeleteList 
            Caption         =   "ลบรายการ"
            Height          =   330
            Left            =   10305
            TabIndex        =   9
            Top             =   135
            Width           =   1140
         End
         Begin VB.CommandButton cmdAddList 
            Caption         =   "เพิ่มรายการ"
            Height          =   330
            Left            =   9150
            TabIndex        =   8
            Top             =   135
            Width           =   1140
         End
      End
      Begin VB.CommandButton cmdDoc_NO 
         Caption         =   "..."
         Height          =   300
         Left            =   3675
         Style           =   1  'Graphical
         TabIndex        =   21
         TabStop         =   0   'False
         Top             =   225
         Width           =   315
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   1
         Left            =   7020
         Style           =   1  'Graphical
         TabIndex        =   22
         TabStop         =   0   'False
         Top             =   225
         Width           =   315
      End
      Begin VB.CommandButton cmdORG_From 
         Caption         =   "..."
         Height          =   300
         Left            =   6570
         Style           =   1  'Graphical
         TabIndex        =   23
         TabStop         =   0   'False
         Top             =   945
         Width           =   345
      End
      Begin VB.CommandButton cmdORG_To 
         Caption         =   "..."
         Height          =   300
         Left            =   6570
         Style           =   1  'Graphical
         TabIndex        =   25
         TabStop         =   0   'False
         Top             =   1305
         Width           =   345
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Height          =   1005
         Left            =   90
         TabIndex        =   31
         Top             =   5130
         Width           =   11535
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   0
            Left            =   5205
            Style           =   1  'Graphical
            TabIndex        =   27
            TabStop         =   0   'False
            Top             =   180
            Width           =   315
         End
         Begin EMS.SmartTextBox txtRespDoc_NO 
            Height          =   315
            Left            =   1305
            TabIndex        =   10
            Top             =   180
            Width           =   1905
            _ExtentX        =   3360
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
         Begin EMS.SmartTextBox txtRemark 
            Height          =   315
            Left            =   1305
            TabIndex        =   12
            Top             =   585
            Width           =   7620
            _ExtentX        =   13441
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   0
            Left            =   3915
            TabIndex        =   11
            Top             =   180
            Width           =   1275
            _ExtentX        =   2249
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            BackColor       =   16777215
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin VB.CommandButton cmdCancelConfirm 
            Caption         =   "ยกเลิกการรับกรมธรรม์"
            Height          =   375
            Left            =   9180
            TabIndex        =   53
            Top             =   180
            Width           =   2310
         End
         Begin VB.CommandButton cmdConfirm 
            Caption         =   "ยืนยันการรับกรมธรรม์"
            Height          =   375
            Left            =   9180
            TabIndex        =   13
            Top             =   180
            Width           =   2310
         End
         Begin VB.Label lblRespDocDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3525
            TabIndex        =   35
            Top             =   180
            Width           =   315
         End
         Begin VB.Label lblRemark 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "หมายเหตุ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   555
            TabIndex        =   34
            Top             =   585
            Width           =   675
         End
         Begin VB.Label lblRespDoc_NO 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่หนังสือออก"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   105
            TabIndex        =   33
            Top             =   180
            Width           =   1125
         End
      End
      Begin EMS.SmartTextBox txtDoc_NO 
         Height          =   315
         Left            =   1380
         TabIndex        =   0
         Top             =   225
         Width           =   2265
         _ExtentX        =   3995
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
      Begin GridEX20.GridEX grdData 
         Height          =   2835
         Left            =   90
         TabIndex        =   7
         Top             =   1755
         Width           =   11535
         _ExtentX        =   20346
         _ExtentY        =   5001
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         PreviewRowLines =   3
         HeaderStyle     =   2
         UseEvenOddColor =   -1  'True
         MethodHoldFields=   -1  'True
         GroupByBoxVisible=   0   'False
         DataMode        =   99
         BackColorBkg    =   16777215
         ColumnHeaderHeight=   285
         IntProp1        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmEMSS171.frx":0000
         FormatStyle(2)  =   "frmEMSS171.frx":00E0
         FormatStyle(3)  =   "frmEMSS171.frx":023C
         FormatStyle(4)  =   "frmEMSS171.frx":02EC
         FormatStyle(5)  =   "frmEMSS171.frx":03A0
         FormatStyle(6)  =   "frmEMSS171.frx":0478
         FormatStyle(7)  =   "frmEMSS171.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmEMSS171.frx":0550
      End
      Begin EMS.SmartTextBox txtORG_From 
         Height          =   315
         Left            =   6930
         TabIndex        =   24
         TabStop         =   0   'False
         Top             =   945
         Width           =   4095
         _ExtentX        =   7223
         _ExtentY        =   556
         BackColor       =   14737632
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
      Begin EMS.SmartTextBox txtORG_To 
         Height          =   315
         Left            =   6930
         TabIndex        =   26
         TabStop         =   0   'False
         Top             =   1305
         Width           =   4095
         _ExtentX        =   7223
         _ExtentY        =   556
         BackColor       =   14737632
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
      Begin MSMask.MaskEdBox mskORG_From 
         Height          =   300
         Left            =   5700
         TabIndex        =   4
         Top             =   945
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskORG_To 
         Height          =   300
         Left            =   5700
         TabIndex        =   6
         Top             =   1305
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   1
         Left            =   5700
         TabIndex        =   1
         Top             =   225
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         BackColor       =   16777215
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtSendFrom 
         Height          =   315
         Left            =   1380
         TabIndex        =   3
         Top             =   945
         Width           =   2265
         _ExtentX        =   3995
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
      Begin EMS.SmartTextBox txtSendTo 
         Height          =   315
         Left            =   1380
         TabIndex        =   5
         Top             =   1305
         Width           =   2265
         _ExtentX        =   3995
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
      Begin VB.Label lblMSG 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   8820
         TabIndex        =   52
         Top             =   225
         Width           =   45
      End
      Begin VB.Label lblORG_To 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ศูนย์เครื่องจักรกลผู้รับ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   4080
         TabIndex        =   41
         Top             =   1305
         Width           =   1560
      End
      Begin VB.Label lblDocDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ลงวันที่"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   5160
         TabIndex        =   40
         Top             =   225
         Width           =   480
      End
      Begin VB.Label lblORG_From 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ศูนย์เครื่องจักรกลผู้ส่ง"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   4110
         TabIndex        =   39
         Top             =   930
         Width           =   1530
      End
      Begin VB.Label lblSendFrom 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "จาก"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1035
         TabIndex        =   38
         Top             =   945
         Width           =   270
      End
      Begin VB.Label lblSendTo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1125
         TabIndex        =   37
         Top             =   1305
         Width           =   180
      End
      Begin VB.Label lblStatus 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "สถานะ - "
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   8325
         TabIndex        =   36
         Top             =   225
         Width           =   3180
      End
      Begin VB.Label lblSendType 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เรื่อง"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   975
         TabIndex        =   32
         Top             =   585
         Width           =   330
      End
      Begin VB.Label lblDoc_NO 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่หนังสือส่ง"
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   300
         TabIndex        =   30
         Top             =   240
         Width           =   1005
      End
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10380
      TabIndex        =   20
      Top             =   6720
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancelSend 
      Caption         =   "ยกเลิกส่งกรมธรรม์"
      Height          =   375
      Left            =   5610
      TabIndex        =   54
      Top             =   6720
      Width           =   1725
   End
End
Attribute VB_Name = "frmEMSS171"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmEMSS171"
Private Const SCREEN_ID = "EMSS171"
Private Const TITLE_NAME = "ทะเบียนรับ - ส่งงานประกันภัย"

Private mLock As clsLockUI
Private iMode As Enum_ScrMode

Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private tmpArray As CgrdArray

Private sSERVICE_OPTION As String

Private ORG_From As Boolean
Private ORG_To As Boolean
Private mOldRowCount As String
Private mFrm180 As Boolean
Private mDOC_NO As String
Private fMenu As Boolean
Private Const CONST_COL_COUNT_HEADER = 23
Private Const CONST_COL_COUNT_DETAIL = 9

Private Enum detail
   ORDER_NO = 0
   Insur_NO
   Insur_Type
   DohNo
   License_Num
   doc_no
   DOC_DATE
   INSUR_PURC_ID
   Insur_EQ_ID
End Enum

Private Enum LookUP
   check = 0
   ORDER_NO
   Insur_NO

   DohNo
   License_Num
   Insur_Type
   doc_no
   DOC_DATE
   INSUR_PURC_ID
   Insur_EQ_ID
End Enum

Private mFromOrgId As String
Private mToORgId As String
Private mInsurPurchaseID As String
Private mInsurSendID As String
Private mSTATUS As String
Private mOldDocNo As String

Public Property Let MENU(pFrom As Boolean)
   fMenu = pFrom
End Property

Public Property Let EMSS180(val As Boolean)
   mFrm180 = val
End Property

Public Property Let SET_DOC_NO(val As String)
   mDOC_NO = val
End Property

'==================================== SUB PROGRAM ==============================
Private Sub ClearField_NonHeader()

   Dim obj As control
   For Each obj In Me
      If (TypeOf obj Is SmartTextBox) And obj.Name <> txtDoc_NO.Name Then
          obj.Text = ""
      End If
      If TypeOf obj Is ComboBox Then
        obj.listindex = -1
      End If
      If TypeOf obj Is MaskEdBox Then
        obj.Text = ClearMskEd(obj)
      End If
   Next obj
   
   mOldRowCount = ""
   mFromOrgId = ""
   mToORgId = ""
   mInsurPurchaseID = ""
   mInsurSendID = ""
   mSTATUS = ""
   lblStatus.Caption = ""
   Call ClearGrid
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle

   Call ClearField_NonHeader
   txtDoc_NO.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub ClearFieldRespDoc()
On Error GoTo ErrHandle

   txtRespDoc_NO.Text = ""
   mskDate(0).Text = gConstMskDate
   txtRemark.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False
'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@
'@@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @
'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@
   
   If Trim$(txtDoc_NO.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblDoc_NO.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtDoc_NO.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(1), True, , lblDocDate.Caption) Then
      mLock.UnlockUI
      If mskDate(1).enabled Then mskDate(1).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboSendType.listindex = -1 Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblSendType.Caption, "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      cboSendType.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtSendFrom.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblSendFrom.Caption, "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtSendFrom.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtSendTo.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblSendTo.Caption, "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtSendTo.SetFocus
      GoTo BEFORE_EXIT
   End If
      
   If Trim$(txtORG_From.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblORG_From.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      mskORG_From.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtORG_To.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblORG_To.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      mskORG_To.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If mCArray.ItemCount <= 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, "กรมธรรม์ ", "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cmdAddList.enabled Then cmdAddList.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function ValidateRespDoc() As Boolean
On Error GoTo ErrHandle

   ValidateRespDoc = False

   If Trim$(txtRespDoc_NO.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblRespDoc_NO.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtRespDoc_NO.SetFocus
      GoTo BEFORE_EXIT
   End If

   If mskDate(0).Text = gConstMskDate Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblRespDocDate.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   ValidateRespDoc = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateRespDoc")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function


Private Sub LoadComboData()
On Error GoTo ErrHandle

   cboSendType.AddItem ("ขอส่งกรมธรรม์ภาคบังคับ")
   cboSendType.AddItem ("ขอส่งกรมธรรม์ภาคสมัครใจ")
   cboSendType.AddItem ("ขอส่งกรมธรรม์ภาคบังคับและภาคสมัครใจ")
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadComboData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Sub


Private Function LoadDataInsurPurchase() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim sData As String
   Dim i As Long
   Dim doc_no As String

   Dim DetailData(CONST_COL_COUNT_DETAIL) As String

   'ข้อมูลสำหรับเก็บลง pipe
   Dim out_Insur_EQ_ID As String
   Dim out_Insur_NO As String
   Dim out_Insur_Type As String
   Dim out_DOH_NO As String
   Dim out_LICENSE_NUM As String
   Dim out_Insur_Purc_ID As String
   Dim out_DOC_NO As String
   Dim out_DOC_DATE As String

   'ตัวเลขบอกลำดับข้อมูลบน pipe
   Dim lng_Insur_EQ_ID As Long
   Dim lng_Insur_NO As Long
   Dim lng_Insur_Type As Long
   Dim lng_DOH_NO As Long
   Dim lng_LICENSE_NUM As Long
   Dim lng_Insur_Purc_ID As Long
   Dim lng_DOC_NO As Long
   Dim lng_DOC_DATE As Long
   Dim blnEOF As Boolean

   LoadDataInsurPurchase = False

   mCArray.Clear
   mCGridEx.Rebind

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then
      GoTo BEFORE_EXIT
   End If

'   doc_no = Trim$(txtInsurPurchase.Text)

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", doc_no) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "UPD_EQUIP_STATUS", "Y") Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, "E1_LstInsurEqForSend", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   out_Insur_EQ_ID = SASDGetValue(gSaSc, rcode, "INSUR_EQ_ID")
   out_Insur_NO = SASDGetValue(gSaSc, rcode, "INSUR_NO")
   out_Insur_Type = SASDGetValue(gSaSc, rcode, "INSUR_TYPE")
   out_DOH_NO = SASDGetValue(gSaSc, rcode, "DOH_NO")
   out_LICENSE_NUM = SASDGetValue(gSaSc, rcode, "LICENSE_NUM")
   out_Insur_Purc_ID = SASDGetValue(gSaSc, rcode, "INSUR_PURC_ID")
   out_DOC_NO = SASDGetValue(gSaSc, rcode, "DOC_NO")
   out_DOC_DATE = SASDGetValue(gSaSc, rcode, "DOC_DATE")
   
   RowCount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))

   lng_Insur_EQ_ID = 1
   lng_Insur_NO = 1
   lng_Insur_Type = 1
   lng_DOH_NO = 1
   lng_LICENSE_NUM = 1
   lng_Insur_Purc_ID = 1
   lng_DOC_NO = 1
   lng_DOC_DATE = 1

   For i = 0 To RowCount - 1
      DetailData(detail.ORDER_NO) = i + 1
      DetailData(detail.Insur_EQ_ID) = Trim$(GetParam(out_Insur_EQ_ID, lng_Insur_EQ_ID, blnEOF))
      DetailData(detail.Insur_NO) = Trim$(GetParam(out_Insur_NO, lng_Insur_NO, blnEOF))
      DetailData(detail.Insur_Type) = Trim$(GetParam(out_Insur_Type, lng_Insur_Type, blnEOF))
      DetailData(detail.DohNo) = Format_Machine(Trim$(GetParam(out_DOH_NO, lng_DOH_NO, blnEOF)))
      DetailData(detail.License_Num) = Trim$(GetParam(out_LICENSE_NUM, lng_LICENSE_NUM, blnEOF))
      DetailData(detail.doc_no) = Trim$(GetParam(out_DOC_NO, lng_DOC_NO, blnEOF))
      DetailData(detail.DOC_DATE) = modDate.ThaiDate(Trim$(GetParam(out_DOC_DATE, lng_DOC_DATE, blnEOF)))
      DetailData(detail.INSUR_PURC_ID) = Trim$(GetParam(out_Insur_Purc_ID, lng_Insur_Purc_ID, blnEOF))
      mInsurPurchaseID = DetailData(detail.INSUR_PURC_ID)
'      DetailData(detail.Insur_EQ_ID) = Trim$(GetParam(out_Insur_EQ_ID, lng_Insur_EQ_ID, blnEOF))
      'mCArray.Add DetailData
   Next i
'   mskDate(2).Text = DetailData(detail.DOC_DATE)
   'mCGridEx.Rebind --Not Show  MainGrid On First Load
   LoadDataInsurPurchase = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataInsurPurchase")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function LoadData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim sData As String
   Dim RowCount As Long
   Dim i As Long
   Dim j As Long
   Dim cls As clsPipeData
   Dim DetailData(CONST_COL_COUNT_DETAIL) As String
   Dim doc_no As String

   LoadData = False


   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then
      GoTo BEFORE_EXIT
   End If

   doc_no = Trim$(txtDoc_NO.Text)

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SEND_DOC_NO", doc_no) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "LOGIN_ORG", gUser.Org_ID) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "E1_GetInsurSendBook", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

 
   mInsurSendID = SASDGetValue(gSaSc, rcode, "INSUR_SEND_ID")
   mInsurPurchaseID = SASDGetValue(gSaSc, rcode, "INSUR_PURC_ID")
   txtDoc_NO.Text = SASDGetValue(gSaSc, rcode, "SEND_DOC_NO")
   mOldDocNo = txtDoc_NO.Text
   mskDate(1).Text = ThaiDate(SASDGetValue(gSaSc, rcode, "SEND_DOC_DATE"))
   txtSendFrom.Text = SASDGetValue(gSaSc, rcode, "SEND_FROM ")
   txtSendTo.Text = SASDGetValue(gSaSc, rcode, "SEND_TO")
   
   sData = SASDGetValue(gSaSc, rcode, "SEND_TYPE")
   If sData = modConstants.LAW_CODE Then
      cboSendType.Text = modConstants.LAW_NAME
   ElseIf sData = modConstants.CLS_CODE Then
      cboSendType.Text = modConstants.CLS_NAME
   ElseIf sData = modConstants.CLL_CODE Then
      cboSendType.Text = modConstants.CLL_NAME
   Else
      cboSendType.listindex = -1
   End If
   
   txtRespDoc_NO.Text = SASDGetValue(gSaSc, rcode, "RESP_DOC_NO")
   If SASDGetValue(gSaSc, rcode, "RESP_DOC_DATE") <> "" Then mskDate(0).Text = ThaiDate(SASDGetValue(gSaSc, rcode, "RESP_DOC_DATE"))
   mFromOrgId = SASDGetValue(gSaSc, rcode, "FROM_ORG_ID")
   txtORG_From.Text = SASDGetValue(gSaSc, rcode, "FROM_ORG_NAME")
   mskORG_From.Text = SASDGetValue(gSaSc, rcode, "FROM_ORG_CODE")
   mToORgId = SASDGetValue(gSaSc, rcode, "TO_ORG_ID")
   txtORG_To.Text = SASDGetValue(gSaSc, rcode, "TO_ORG_NAME")
   mskORG_To.Text = SASDGetValue(gSaSc, rcode, "TO_ORG_CODE")
   txtRemark.Text = SASDGetValue(gSaSc, rcode, "REMARK")
   mSTATUS = SASDGetValue(gSaSc, rcode, "SEND_STATUS")
   txtCreateUser.Text = SASDGetValue(gSaSc, rcode, "CREATE_USER")
   txtCreateDate.Text = UserDateToThai(SASDGetValue(gSaSc, rcode, "CREATE_DATETIME"))
   txtUpdateUser.Text = SASDGetValue(gSaSc, rcode, "UPDATE_USER")
   txtUpdateDate.Text = UserDateToThai(SASDGetValue(gSaSc, rcode, "UPDATE_DATETIME"))
'   txtInsurPurchase.Text = SASDGetValue(gSaSc, rcode, "DOC_NO")
'   If SASDGetValue(gSaSc, rcode, "DOC_DATE") <> "" Then mskDate(2).Text = ThaiDate(SASDGetValue(gSaSc, rcode, "DOC_DATE"))
   
   RowCount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))
   mOldRowCount = RowCount
   If RowCount <= 0 Then GoTo BEFORE_EXIT
   Set cls = New clsPipeData
   Call cls.init(gSaSc, ColumnPipe, RowCount, CONST_COL_COUNT_DETAIL, rcode)
   mCArray.Clear
   
   Call cls.SetValue(detail.Insur_EQ_ID, "INSUR_EQ_ID")
   Call cls.SetValue(detail.Insur_NO, "INSUR_NO")
   Call cls.SetValue(detail.Insur_Type, "INSUR_TYPE")
   Call cls.SetValue(detail.DohNo, "DOH_NO")
   Call cls.SetValue(detail.License_Num, "LICENSE_NUM")
   Call cls.SetValue(detail.doc_no, "DOC_NO")
   Call cls.SetValue(detail.DOC_DATE, "DOC_DATE")
   Call cls.SetValue(detail.INSUR_PURC_ID, "INSUR_PURC_ID")
   
   Set tmpArray = New CgrdArray
   Call tmpArray.init(CONST_COL_COUNT_DETAIL)
   For i = 0 To RowCount - 1
      DetailData(detail.ORDER_NO) = i + 1
      DetailData(detail.Insur_NO) = cls.GetValue(detail.Insur_NO)
      DetailData(detail.Insur_Type) = cls.GetValue(detail.Insur_Type)
      DetailData(detail.DohNo) = Format_Machine(cls.GetValue(detail.DohNo))
      DetailData(detail.License_Num) = cls.GetValue(detail.License_Num)
      DetailData(detail.doc_no) = cls.GetValue(detail.doc_no)
      DetailData(detail.DOC_DATE) = ThaiDate(cls.GetValue(detail.DOC_DATE))
      DetailData(detail.INSUR_PURC_ID) = cls.GetValue(detail.INSUR_PURC_ID)
      DetailData(detail.Insur_EQ_ID) = cls.GetValue(detail.Insur_EQ_ID)
      mCArray.Add DetailData
      tmpArray.Add DetailData
   Next i
   
   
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

Private Function UpdateStatus(serviceOption As String) As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long

   UpdateStatus = False
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", serviceOption) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RESP_DOC_NO", Trim$(txtRespDoc_NO.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RESP_DOC_DATE", DateDMY2YMD(mskDate(0).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REMARK", Trim$(txtRemark.Text)) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "E1_UpdInsurSendStatus", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   UpdateStatus = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateStatus")
   Err.Raise gErrhandler.LastErrNo, "AddData", gErrhandler.LastErrMsg
End Function


Private Function DeleteData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim Insur_EQ_ID As String
   
   Dim i As Long

   DeleteData = False
   
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then
      GoTo BEFORE_EXIT
   End If

   '================== HEADER ==================
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "INSUR_SEND_ID", mInsurSendID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ROW_COUNT_N", mCArray.ItemCount) Then GoTo BEFORE_EXIT

   '================== DETAIL ==================
   For i = 1 To mCArray.ItemCount
      Insur_EQ_ID = Trim$((mCArray(i, detail.Insur_EQ_ID)))
      If Not SASDAddVar_Array(gSaSc, pSASD, "INSUR_EQ_ID", Insur_EQ_ID, i) Then GoTo BEFORE_EXIT
   Next i

   If Not modUtil.CallService(gSaSc, "E1_DelInsurSendBook", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT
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

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearField
   iMode = Add
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   
   Call EnabledDetailReciever(False)
   
   mskORG_From.Text = Format_Org(gUser.Org_Code & gUser.Org_SubCode)
   txtORG_From.Text = gUser.Org_Name
   mFromOrgId = gUser.Org_ID
   mLock.UnlockUI
   txtDoc_NO.SetFocus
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

Private Function CheckDataAvailabled() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
CheckDataAvailabled = False
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
'   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", txtInsurPurchase.Text) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "E1_LstInsurEqForSend", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
CheckDataAvailabled = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckDataAvailabled")
   Err.Raise gErrhandler.LastErrNo, "CheckDataAvailabled", gErrhandler.LastErrMsg
End Function


Private Sub cmdAddList_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim count As Long
   Dim i As Long
   Dim Index As Long
   Dim tmpArray As CgrdArray
   Dim frm As frmEMSS173
   Dim pData() As String
   Set frm = New frmEMSS173
        
   Set frm.Insur_EQ_ID_List = mCArray
   
   Load frm

   frm.Show vbModal
   
   If frm.Cancel Then Set frm = Nothing: GoTo BEFORE_EXIT
    
   Set tmpArray = frm.data
   count = tmpArray.ItemCount
   
'   mCArray.Clear

   ReDim pData(CONST_COL_COUNT_DETAIL) As String
   Index = mCArray.ItemCount + 1
   For i = 1 To count
      If val(tmpArray(i, LookUP.check)) = 0 Then GoTo NEXT_LOOP
      pData(detail.ORDER_NO) = Index
      pData(detail.Insur_NO) = tmpArray(i, LookUP.Insur_NO)
      pData(detail.Insur_Type) = tmpArray(i, LookUP.Insur_Type)
      pData(detail.DohNo) = tmpArray(i, LookUP.DohNo)
      pData(detail.License_Num) = tmpArray(i, LookUP.License_Num)
      pData(detail.doc_no) = tmpArray(i, LookUP.doc_no)
      pData(detail.DOC_DATE) = tmpArray(i, LookUP.DOC_DATE)
      pData(detail.INSUR_PURC_ID) = tmpArray(i, LookUP.INSUR_PURC_ID)
      pData(detail.Insur_EQ_ID) = tmpArray(i, LookUP.Insur_EQ_ID)
      mCArray.Add pData
      Index = Index + 1
NEXT_LOOP:
   Next i
   mCGridEx.Rebind
   
   Set frm = Nothing
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAddList_Click")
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

   If iMode = Add Then
      Call ClearField
      iMode = Initial
   ElseIf iMode = edit Then
      Call ClearField_NonHeader
      txtDoc_NO.Text = mOldDocNo
      Call LoadData
      iMode = Ready
   End If
   
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   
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
'
Private Sub cmdCancelConfirm_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


   If Not UpdateStatus("4") Then GoTo BEFORE_EXIT
   If Not LoadData Then GoTo BEFORE_EXIT
   iMode = Ready
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   Call ClearFieldRespDoc
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelConfirm_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCencelSend_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCencelSend_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancelSend_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

    
   If Not UpdateStatus("3") Then GoTo BEFORE_EXIT
   If Not LoadData Then GoTo BEFORE_EXIT
   iMode = Ready
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   
   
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

Private Sub cmdConfirm_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Trim$(txtRespDoc_NO.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblRespDoc_NO.Caption, "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtRespDoc_NO.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(0), True, , "วันที่", , True) Then
      mLock.UnlockUI
      mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   
   If Not UpdateStatus(modConstants.RECEIPT_NO) Then GoTo BEFORE_EXIT
   If Not LoadData Then GoTo BEFORE_EXIT
   iMode = Ready
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   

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

Private Sub cmdDeleteList_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim i As Long
   If grdData.row <= 0 Then GoTo BEFORE_EXIT
   mCArray.Remove (grdData.row)
   
   For i = 1 To mCArray.ItemCount
      mCArray(i, detail.ORDER_NO) = i
   Next i
   mCGridEx.Rebind
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDeleteList_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDoc_NO_Click()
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
   Call gErrhandler.LogError(MODULE_NAME, "cmdDoc_NO_Click")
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
   

   iMode = edit
   Call SetMode(Me, iMode)
   Call SetButton(iMode)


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

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not ValidateData Then GoTo BEFORE_EXIT
   
   If iMode = Add Then
      If Not InsrtData Then GoTo BEFORE_EXIT
   ElseIf iMode = edit Then
      If Not UpdateData Then GoTo BEFORE_EXIT
   End If
   If Not LoadData Then GoTo BEFORE_EXIT
   iMode = Ready
   Call SetMode(Me, iMode)
   Call SetButton(iMode)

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

Private Sub cmdSend_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
    
   If Not UpdateStatus(modConstants.SEND_NO) Then GoTo BEFORE_EXIT
   If Not LoadData Then GoTo BEFORE_EXIT
   iMode = Ready
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   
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

'================================== EVENT FORM ======================================

Private Sub Form_Load()
On Error GoTo ErrHandle

   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   

   Me.tag = SCREEN_ID & "-" & gCurrBudgetEquipType
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdDoc_NO.tag = "SEARCH"
   cmdSend.tag = "SEND"
   cmdConfirm.tag = "CONFIRM"
   
'   cmdCancelConfirm.tag  =
'   cmdCencelSend.Tag =

   Call InitForm_Style(Me, True, True)
   Call initGrid
   Call LoadComboData
   
   Dim i As Integer
   For i = 0 To cmdDate.count - 1
      cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
   Next
   
   iMode = Initial
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   
   If mFrm180 Then
      txtDoc_NO.Text = mDOC_NO
      If Not LoadData Then GoTo BEFORE_EXIT
      iMode = Ready
      Call SetMode(Me, iMode)
      Call SetButton(iMode)
   End If
   
   SendKeys "{TAB}"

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

   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   Err.Raise gErrhandler.LastErrNo, "Form_Activate", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEx = Nothing
   Set mCArray = Nothing
   Set frmEMSS171 = Nothing

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'================================== EVENT GRID ======================================

Private Function initGrid() As Boolean
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)
  
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "กรมธรรม์เลขที่", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทกรมธรรม์", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขทะเบียน", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อ้างอิงเลขที่สั่งซื้อ", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลงวันที่", 2, jgexAlignCenter)
   
   m_TotalWidth = 13
   
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 350)
   Call mCArray.init(CONST_COL_COUNT_DETAIL)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   grdData.AllowEdit = False

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initGrid")
   Err.Raise gErrhandler.LastErrNo, "initGrid", gErrhandler.LastErrMsg
End Function


'================================== EVENT KEYDOWN ======================================

'======================================= EVENT BUTTON ================================

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate(Index))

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

Private Sub cmdORG_From_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim frm As frmEMSS138
   Set frm = New frmEMSS138
   
   frm.gService_Type = gOrgLevel.Department
   frm.gAmphur_Level = "Y"
   
   Load frm
   frm.Show vbModal
   
   If Not frm.SelectCancel Then
      mFromOrgId = frm.gORG_ID
      mskORG_From.Text = Format_OrgAddress(frm.gORG_CODE & frm.gORG_SUBCODE)
      txtORG_From.Text = frm.gORG_NAME
   End If
   
BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdORG_From_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdORG_To_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim frm As frmEMSS138
   Set frm = New frmEMSS138

   frm.gService_Type = gOrgLevel.Department
   frm.gAmphur_Level = "Y"
   
   Load frm
   frm.Show vbModal
   
   If Not frm.SelectCancel Then
      mToORgId = frm.gORG_ID
      mskORG_To.Text = Format_OrgAddress(frm.gORG_CODE & frm.gORG_SUBCODE)
      txtORG_To.Text = frm.gORG_NAME
   End If
   
BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdORG_To_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'======================================= CONTROL BUTTON ================================

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   
   If mFrm180 Then
      Dim frm As frmEMSS180
      Set frm = New frmEMSS180
      frm.FrmMainMenu = fMenu
      Load frm
      Call Openform_Child(frm, , True)
   End If
   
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
Private Sub SearchClick()
On Error GoTo ErrHandle
   
   Dim frm As frmEMSS172
   Set frm = New frmEMSS172
   
   Load frm
   frm.Show vbModal
   If frm.Cancel Then GoTo BEFORE_EXIT
   txtDoc_NO.Text = frm.doc_no
   mskDate(1).Text = frm.DOC_DATE
   
   If Not LoadData Then GoTo BEFORE_EXIT
   iMode = Ready
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SearchClick")
   Err.Raise gErrhandler.LastErrNo, "SearchClick", gErrhandler.LastErrMsg
End Sub
Private Sub cmdDelete_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim sDetail As String
   sDetail = Replace(TITLE_NAME, "ข้อมูล", "")

   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   If Not DeleteData Then GoTo BEFORE_EXIT
   Call ClearField
   iMode = Initial
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   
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

Private Sub SetButton(p_iActMode As Enum_ScrMode)
On Error GoTo ErrHandle
Dim obj As control

   Select Case p_iActMode
      Case Initial
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox And obj.Name <> txtDoc_NO.Name Then
               obj.Locked = True
            End If
            If TypeOf obj Is GridEx Then
               obj.enabled = True
            End If
            If TypeOf obj Is ComboSelect Then
               obj.enabled = False
               obj.Locked = True
            End If
            If TypeOf obj Is ComboBox Then
               obj.enabled = False
            End If
            If TypeOf obj Is MaskEdBox Then
               obj.enabled = False
               If obj.Name = mskDate(0).Name Then cmdDate(obj.Index).enabled = False
            End If
         Next obj
         cmdDoc_NO.enabled = cBoolTag(cmdDoc_NO.tag)
'         mskDate(2).enabled = False
'         cmdDate(2).enabled = False
         mskDate(0).enabled = False
         cmdDate(0).enabled = False
         cmdORG_From.enabled = False
         cmdORG_To.enabled = False
'         cmdInsurPurchase.enabled = False
         cmdConfirm.enabled = False
         txtDoc_NO.Locked = False
         cmdAddList.enabled = False
         cmdDeleteList.enabled = False
      Case Add
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.Locked = False
            End If
            If TypeOf obj Is GridEx Then
               obj.enabled = True
            End If
            If TypeOf obj Is ComboBox Then
               obj.enabled = True
            End If
            If TypeOf obj Is ComboSelect Then
               obj.enabled = True
               obj.Locked = False
            End If
            If TypeOf obj Is MaskEdBox Then
               obj.enabled = True
               If obj.Name = mskDate(0).Name Then cmdDate(obj.Index).enabled = True
            End If
         Next obj
         cmdDoc_NO.enabled = False
'         mskDate(2).enabled = False
'         cmdDate(2).enabled = False
         mskDate(0).enabled = False
         cmdDate(0).enabled = False
         txtDoc_NO.Locked = False
         txtDoc_NO.enabled = True
         
         cmdORG_From.enabled = False
         cmdORG_To.enabled = True
'         cmdInsurPurchase.enabled = True
         mskORG_From.enabled = False
         cmdAddList.enabled = True
         cmdDeleteList.enabled = True
         cmdConfirm.enabled = False
         
      Case edit
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
                  obj.Locked = False
            End If
            If TypeOf obj Is GridEx Then
               obj.enabled = True
            End If
            If TypeOf obj Is ComboBox Then
               obj.enabled = True
            End If
            If TypeOf obj Is ComboSelect Then
               obj.enabled = True
               obj.Locked = False
            End If
            If TypeOf obj Is MaskEdBox Then
               obj.enabled = True
               If obj.Name = mskDate(0).Name Then cmdDate(obj.Index).enabled = True
            End If
         Next obj
         cmdDoc_NO.enabled = False
'         mskDate(2).enabled = False
         txtDoc_NO.Locked = False
         txtDoc_NO.enabled = True
         
         cmdORG_From.enabled = False
         cmdORG_To.enabled = True
'         cmdInsurPurchase.enabled = True
         mskORG_From.enabled = False
         cmdAddList.enabled = True
         cmdDeleteList.enabled = True
         cmdConfirm.enabled = False
      Case Ready
         For Each obj In Me
            If TypeOf obj Is SmartTextBox And obj.Name <> txtDoc_NO.Name Then
               obj.Locked = True
            End If
            If TypeOf obj Is GridEx Then
               obj.enabled = True
            End If
            If TypeOf obj Is ComboBox Then
               obj.enabled = False
            End If
            If TypeOf obj Is ComboSelect Then
               obj.enabled = False
               obj.Locked = True
            End If
            If TypeOf obj Is MaskEdBox Then
               obj.enabled = False
               If obj.Name = mskDate(0).Name Then cmdDate(obj.Index).enabled = False
            End If
         Next obj
         txtDoc_NO.Locked = False
         cmdDoc_NO.enabled = cBoolTag(cmdDoc_NO.tag)
'         mskDate(2).enabled = False
         
         cmdORG_From.enabled = False
         cmdORG_To.enabled = False
'         cmdInsurPurchase.enabled = False
         cmdAddList.enabled = False
         cmdDeleteList.enabled = False
         cmdConfirm.enabled = False
         cmdConfirm.Visible = True
   End Select
Call chkStatus
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButton")
   Err.Raise gErrhandler.LastErrNo, "SetButton", gErrhandler.LastErrMsg
End Sub
Private Sub EnabledHeader(val As Boolean)
On Error GoTo ErrHandle

   If mFromOrgId <> gUser.Org_ID Then val = False
   cmdDate(1).enabled = val
   cboSendType.enabled = val
   txtSendFrom.Locked = Not val
   txtSendTo.Locked = Not val
'   txtInsurPurchase.Locked = Not val
'   cmdInsurPurchase.enabled = val
   cmdORG_To.enabled = val
   mskORG_To.enabled = val
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "enabledHeader")
   Err.Raise gErrhandler.LastErrNo, "enabledHeader", gErrhandler.LastErrMsg
End Sub

Private Sub EnabledDetailReciever(val As Boolean)
On Error GoTo ErrHandle

   If mToORgId <> gUser.Org_ID And mFromOrgId <> gUser.Org_ID Then val = False
   txtRespDoc_NO.Locked = Not val
   txtRemark.Locked = Not val
   mskDate(0).enabled = val
   cmdDate(0).enabled = val
   cmdConfirm.enabled = val And cBoolTag(cmdConfirm.tag)
   cmdCancelSend.enabled = val And cBoolTag(cmdCancelSend.tag)
         
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EnabledDetailReciever")
   Err.Raise gErrhandler.LastErrNo, "EnabledDetailReciever", gErrhandler.LastErrMsg
End Sub

Private Sub EnableDetailSender(val As Boolean)
On Error GoTo ErrHandle
   If mFromOrgId <> gUser.Org_ID Then val = False
   cmdAddList.enabled = val
   cmdDeleteList.enabled = val
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EnableDetailSender")
   Err.Raise gErrhandler.LastErrNo, "EnableDetailSender", gErrhandler.LastErrMsg
End Sub

Private Sub mskORG_From_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


   txtORG_From.Text = ""
   mFromOrgId = ""

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskORG_From_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskORG_From_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(mskORG_From)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskORG_From_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "mskORG_From_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub mskORG_From_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
If Not mLock.LockUI Then
   Exit Sub
End If

   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   Dim orgCode As String
   Dim orgSubCode As String
   Dim orgName As String
   
   Call getOrg(orgCode, orgSubCode, mFromOrgId, orgName, mskORG_From.Text)
   
   txtORG_From.Text = orgName
   mskORG_From.Text = Format_Org(orgCode & orgSubCode)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskORG_From_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskORG_To_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


   txtORG_To.Text = ""
   mToORgId = ""
   


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskORG_To_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskORG_To_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskORG_To)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskORG_To_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskORG_To_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   Dim orgCode As String
   Dim orgSubCode As String
   Dim orgName As String
   
   Call getOrg(orgCode, orgSubCode, mToORgId, orgName, mskORG_To.Text)
   
   txtORG_To.Text = orgName
   mskORG_To.Text = Format_Org(orgCode & orgSubCode)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskORG_To_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDoc_NO_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If iMode <> Ready Then GoTo BEFORE_EXIT
   
   Call ClearField_NonHeader
   iMode = Initial
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtDoc_NO_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtDoc_no_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If iMode = edit Or iMode = Add Then GoTo BEFORE_EXIT
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   If Not CheckKeyPress_Permission(cmdSearch.tag, KeyAscii) Then GoTo BEFORE_EXIT
   If Not LoadData Then GoTo BEFORE_EXIT
   
   iMode = Ready
   Call SetMode(Me, iMode)
   Call SetButton(iMode)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtDoc_NO_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle

'   mskDate(2).Text = ClearMskEd(mskDate(2))
   If mCArray.ItemCount <= 0 Then GoTo BEFORE_EXIT
   mCArray.Clear
   mCGridEx.Rebind
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Function AddVar(pSASD As Long) As Boolean
On Error GoTo ErrHandle
AddVar = False
Dim i As Long
Dim tmp As String
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "LOGIN_ORG", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "INSUR_SEND_ID", mInsurSendID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SEND_DOC_NO", Trim$(txtDoc_NO.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SEND_DOC_DATE", DateDMY2YMD(mskDate(1))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SEND_FROM", Trim$(txtSendFrom.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SEND_TO", Trim$(txtSendTo.Text)) Then GoTo BEFORE_EXIT


   If cboSendType.Text = modConstants.LAW_NAME Then
      tmp = modConstants.LAW_CODE
   ElseIf cboSendType.Text = modConstants.CLS_NAME Then
      tmp = modConstants.CLS_CODE
   ElseIf cboSendType.Text = modConstants.CLL_NAME Then
      tmp = modConstants.CLL_CODE
   Else
      tmp = ""
   End If
   If Not SASDAddVar(gSaSc, pSASD, "SEND_TYPE", tmp) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FROM_ORG_ID", mFromOrgId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TO_ORG_ID", mToORgId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SEND_STATUS", mSTATUS) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT
   
   For i = 0 To mCArray.ItemCount - 1
      If iMode = Add Then
         If Not SASDAddVar_Array(gSaSc, pSASD, "INSUR_EQ_ID", mCArray(i + 1, detail.Insur_EQ_ID), i) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "INSUR_PURC_ID", mCArray(i + 1, detail.INSUR_PURC_ID), i) Then GoTo BEFORE_EXIT
      End If
      
      If iMode = edit Then If Not SASDAddVar_Array(gSaSc, pSASD, "NEW_INSUR_EQ_ID", mCArray(i + 1, detail.Insur_EQ_ID), i) Then GoTo BEFORE_EXIT
   Next i
   
   If Not SASDAddVar(gSaSc, pSASD, "ROW_COUNT_N", mCArray.ItemCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "NEW_ROW_COUNT_N", mCArray.ItemCount) Then GoTo BEFORE_EXIT
  
AddVar = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVar")
   Err.Raise gErrhandler.LastErrNo, "AddVar", gErrhandler.LastErrMsg
End Function


Private Function chkStatus()
On Error GoTo ErrHandle
   
   
'   cmdCancelSend.enabled = False
'   cmdCancelSend.Visible = False
'   cmdCancelConfirm.enabled = False
'   cmdCancelConfirm.Visible = False
   
         
   Select Case mSTATUS
      Case modConstants.DO_CODE
         lblStatus.Caption = "สถานะ : " & modConstants.DO_NAME
         cmdSend.enabled = True And (iMode = Ready) And (mFromOrgId = gUser.Org_ID) And cBoolTag(cmdSend.tag)
         cmdSend.Visible = True
         cmdCancelConfirm.Visible = False
         cmdCancelSend.Visible = False
         Call EnableDetailSender(True And (iMode = edit))
         Call EnabledHeader(True And (iMode = edit))
         Call EnabledDetailReciever(False)
      Case modConstants.SEND_CODE
         lblStatus.Caption = "สถานะ : " & modConstants.SEND_NAME
         cmdSend.enabled = False
         cmdDelete.enabled = False
         cmdEdit.enabled = False
         cmdCancelConfirm.Visible = False
         cmdCancelSend.Visible = True
         cmdSend.Visible = False
         Call EnabledDetailReciever(True And (iMode = Ready))
         Call EnableDetailSender(False)
         Call EnabledHeader(False)
      Case modConstants.RECEIPT_CODE
         lblStatus.Caption = "สถานะ : " & modConstants.RECEIPT_NAME
         cmdSend.enabled = False
         cmdEdit.enabled = False
         cmdDelete.enabled = False
         cmdCancelConfirm.Visible = True
         cmdCancelSend.Visible = False
         cmdSend.Visible = False
         Call EnabledDetailReciever(False)
         Call EnableDetailSender(False)
         Call EnabledHeader(False)
      Case Else:
         lblStatus.Caption = ""
         cmdSend.enabled = False
         cmdSend.Visible = False
         cmdCancelConfirm.Visible = False
         cmdCancelSend.Visible = False
         Call EnabledDetailReciever(False)
   End Select
   
   If mFromOrgId = gUser.Org_ID Then
      cmdEdit.enabled = cBoolTag(cmdEdit.tag) And modConstants.RECEIPT_CODE <> mSTATUS And modConstants.SEND_CODE <> mSTATUS
      cmdDelete.enabled = cBoolTag(cmdDelete.tag) And modConstants.RECEIPT_CODE <> mSTATUS And modConstants.SEND_CODE <> mSTATUS
   Else
      cmdEdit.enabled = False
      cmdDelete.enabled = False
   End If
   

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChkStatus")
   Err.Raise gErrhandler.LastErrNo, "ChkStatus", gErrhandler.LastErrMsg
End Function

Private Function InsrtData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
InsrtData = False
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SEND_STATUS", DO_CODE) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "E1_InsInsurSendBook", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
InsrtData = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "InsrtData")
   Err.Raise gErrhandler.LastErrNo, "InsrtData", gErrhandler.LastErrMsg
End Function

Private Function UpdateData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim i As Long
UpdateData = False
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "OLD_ROW_COUNT_N", tmpArray.ItemCount) Then GoTo BEFORE_EXIT
   
   For i = 0 To tmpArray.ItemCount - 1
      If Not SASDAddVar_Array(gSaSc, pSASD, "OLD_INSUR_EQ_ID", tmpArray(i + 1, detail.Insur_EQ_ID), i) Then GoTo BEFORE_EXIT
   Next i
   
   If Not CallService(gSaSc, "E1_UpdInsurSendBook", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
UpdateData = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateData")
   Err.Raise gErrhandler.LastErrNo, "EditData", gErrhandler.LastErrMsg
End Function
