VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS208 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7410
   ClientLeft      =   105
   ClientTop       =   105
   ClientWidth     =   12105
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7410
   ScaleWidth      =   12105
   ShowInTaskbar   =   0   'False
   Visible         =   0   'False
   Begin VB.CommandButton cmdRent_Rate 
      Caption         =   "สำเนาอัตราค่าเช่า"
      Height          =   375
      Left            =   7515
      TabIndex        =   16
      Top             =   7110
      Visible         =   0   'False
      Width           =   1440
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   19
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   12
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1380
      TabIndex        =   13
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2760
      TabIndex        =   14
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   7635
      TabIndex        =   17
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   9000
      TabIndex        =   18
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4140
      TabIndex        =   15
      Top             =   6720
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6795
      Left            =   0
      TabIndex        =   20
      Top             =   -90
      Width           =   11715
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   435
         Left            =   60
         TabIndex        =   42
         Top             =   6210
         Width           =   11385
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   720
            TabIndex        =   43
            Top             =   135
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Locked          =   -1  'True
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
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
            Left            =   3420
            TabIndex        =   44
            Top             =   135
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Locked          =   -1  'True
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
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
            Left            =   6315
            TabIndex        =   45
            Top             =   135
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Locked          =   -1  'True
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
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
            Left            =   9360
            TabIndex        =   46
            Top             =   135
            Width           =   2025
            _ExtentX        =   3572
            _ExtentY        =   556
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Locked          =   -1  'True
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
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
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5580
            TabIndex        =   50
            Top             =   180
            Width           =   735
         End
         Begin VB.Label Label5 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8400
            TabIndex        =   49
            Top             =   180
            Width           =   915
         End
         Begin VB.Label Label1 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2760
            TabIndex        =   48
            Top             =   180
            Width           =   855
         End
         Begin VB.Label Label2 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   180
            TabIndex        =   47
            Top             =   180
            Width           =   555
         End
      End
      Begin EMS.SmartTextBox txtRemark 
         Height          =   315
         Left            =   1890
         TabIndex        =   3
         Top             =   570
         Width           =   7995
         _ExtentX        =   14102
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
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
         Height          =   300
         Index           =   1
         Left            =   9525
         Style           =   1  'Graphical
         TabIndex        =   39
         Top             =   180
         Width           =   315
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   6840
         Style           =   1  'Graphical
         TabIndex        =   37
         Top             =   180
         Width           =   315
      End
      Begin VB.CommandButton cmdNum_id 
         Caption         =   "..."
         Height          =   300
         Left            =   4410
         Style           =   1  'Graphical
         TabIndex        =   36
         Top             =   180
         Width           =   315
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Height          =   2145
         Left            =   600
         TabIndex        =   23
         Top             =   4080
         Width           =   10455
         Begin VB.ComboBox cboType_Rent 
            Height          =   315
            Left            =   2565
            TabIndex        =   8
            Top             =   1380
            Width           =   1935
         End
         Begin VB.CommandButton cmd2 
            Caption         =   "แก้ไขรายการ"
            Height          =   300
            Left            =   8955
            TabIndex        =   10
            Top             =   645
            Width           =   1335
         End
         Begin VB.CommandButton cmd3 
            Caption         =   "ลบรายการ"
            Height          =   300
            Left            =   8970
            TabIndex        =   11
            Top             =   1005
            Width           =   1335
         End
         Begin VB.CommandButton cmdGroupType 
            Caption         =   "..."
            Height          =   300
            Left            =   3420
            Style           =   1  'Graphical
            TabIndex        =   26
            TabStop         =   0   'False
            Top             =   630
            Width           =   315
         End
         Begin VB.CommandButton cmdEng_id 
            Caption         =   "..."
            Height          =   300
            Left            =   3420
            Style           =   1  'Graphical
            TabIndex        =   25
            TabStop         =   0   'False
            Top             =   285
            Width           =   315
         End
         Begin VB.CommandButton cmdState 
            Caption         =   "..."
            Height          =   300
            Left            =   3420
            Style           =   1  'Graphical
            TabIndex        =   24
            TabStop         =   0   'False
            Top             =   1005
            Width           =   315
         End
         Begin EMS.SmartTextBox txtEqTypeCode 
            Height          =   315
            Left            =   2565
            TabIndex        =   5
            Top             =   285
            Width           =   810
            _ExtentX        =   1429
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   0
            MaxLength       =   2
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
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
         Begin EMS.SmartTextBox txtPrEqTypeName 
            Height          =   315
            Left            =   3780
            TabIndex        =   27
            TabStop         =   0   'False
            Top             =   645
            Width           =   5115
            _ExtentX        =   9022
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
         Begin EMS.SmartTextBox txtPrEqType 
            Height          =   315
            Left            =   2565
            TabIndex        =   6
            Top             =   645
            Width           =   810
            _ExtentX        =   1429
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   2
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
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
         Begin EMS.SmartTextBox txtEqTypeName 
            Height          =   315
            Left            =   3780
            TabIndex        =   28
            TabStop         =   0   'False
            Top             =   285
            Width           =   5100
            _ExtentX        =   8996
            _ExtentY        =   556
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
         Begin EMS.SmartTextBox txtPrEqIndTypeName 
            Height          =   315
            Left            =   3780
            TabIndex        =   29
            TabStop         =   0   'False
            Top             =   1005
            Width           =   5115
            _ExtentX        =   9022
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
         Begin EMS.SmartTextBox txtPrEqIndType 
            Height          =   315
            Left            =   2565
            TabIndex        =   7
            Top             =   1005
            Width           =   810
            _ExtentX        =   1429
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   1
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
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
         Begin EMS.SmartTextBox txtRentRate 
            Height          =   315
            Left            =   2565
            TabIndex        =   9
            Top             =   1725
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   3
            MaxValue        =   9999999999999.99
            MaxLength       =   20
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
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
         Begin VB.CommandButton cmd1 
            Caption         =   "เพิ่มรายการ"
            Height          =   300
            Left            =   8955
            TabIndex        =   4
            Top             =   285
            Width           =   1335
         End
         Begin VB.Label lblPrEqTypeCode 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "กลุ่มประเภทเครื่องจักรกลเอกชน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   270
            TabIndex        =   35
            Top             =   690
            Width           =   2265
         End
         Begin VB.Label lblEqTypeCode 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รหัสเครื่องจักรกล"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1335
            TabIndex        =   34
            Top             =   330
            Width           =   1200
         End
         Begin VB.Label lblRentType 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประเภทค่าเช่าเครื่องจักรกลเอกชน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   120
            TabIndex        =   33
            Top             =   1410
            Width           =   2400
         End
         Begin VB.Label lblPrEqIndType 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "กลุ่มสภาพเครื่องจักรกลเอกชน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   435
            TabIndex        =   32
            Top             =   1050
            Width           =   2100
         End
         Begin VB.Label lblRentRate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "อัตราค่าเช่า"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1740
            TabIndex        =   31
            Top             =   1770
            Width           =   795
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "บาท"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3885
            TabIndex        =   30
            Top             =   1770
            Width           =   285
         End
      End
      Begin EMS.SmartTextBox txtCommitDoc 
         Height          =   315
         Left            =   1890
         TabIndex        =   0
         Top             =   180
         Width           =   2475
         _ExtentX        =   4366
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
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
         Height          =   3105
         Left            =   600
         TabIndex        =   22
         Top             =   960
         Width           =   10440
         _ExtentX        =   18415
         _ExtentY        =   5477
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         PreviewRowLines =   3
         HeaderStyle     =   2
         MethodHoldFields=   -1  'True
         GroupByBoxVisible=   0   'False
         RowHeaders      =   -1  'True
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         ColumnsCount    =   5
         Column(1)       =   "frmEMSS208.frx":0000
         Column(2)       =   "frmEMSS208.frx":0150
         Column(3)       =   "frmEMSS208.frx":026C
         Column(4)       =   "frmEMSS208.frx":0384
         Column(5)       =   "frmEMSS208.frx":04A4
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmEMSS208.frx":05F4
         FormatStyle(2)  =   "frmEMSS208.frx":06D4
         FormatStyle(3)  =   "frmEMSS208.frx":0830
         FormatStyle(4)  =   "frmEMSS208.frx":08E0
         FormatStyle(5)  =   "frmEMSS208.frx":0994
         FormatStyle(6)  =   "frmEMSS208.frx":0A6C
         FormatStyle(7)  =   "frmEMSS208.frx":0B24
         ImageCount      =   0
         PrinterProperties=   "frmEMSS208.frx":0B44
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   0
         Left            =   5700
         TabIndex        =   1
         Top             =   180
         Width           =   1095
         _ExtentX        =   1931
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
         Left            =   8385
         TabIndex        =   2
         Top             =   180
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label Label11 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "หมายเหตุ"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   120
         TabIndex        =   41
         Top             =   570
         Width           =   1650
      End
      Begin VB.Label lblDate2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เริ่มใช้วันที่"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   7560
         TabIndex        =   40
         Top             =   180
         Width           =   765
      End
      Begin VB.Label lblDate1 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ลงวันที่"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   5115
         TabIndex        =   38
         Top             =   180
         Width           =   525
      End
      Begin VB.Label lblDocNo 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่หนังสืออนุมัติ"
         ForeColor       =   &H000000FF&
         Height          =   255
         Left            =   600
         TabIndex        =   21
         Top             =   180
         Width           =   1275
      End
   End
End
Attribute VB_Name = "frmEMSS208"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mServiceName As String
Private mPasssearch As Boolean
Private mOldEqTypeCode As String
Private mOldPrEqType As String
Private mOldPrEqIndTypeCode As String
Private mSCREEN_NO As String
Private mAgrd As CgrdArray
Private mGrdData As CGridEX
Private mMode As Enum_ScrMode
Private mSubMode As Enum_ScrMode
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS208"
Private Const SCREEN_ID = "EMSS208"
Private Const TITLE_NAME = "กำหนดอัตราค่าเช่าเครื่องจักรกลเอกชน"

Private Const C_COLUMN = 9
Private Const C_PR_RATE_ID = 0
Private Const C_DOC_NO = 1
Private Const C_DOC_DATE = 2
Private Const C_EFF_DATE = 3
Private Const C_REMARK = 4
Private Const C_CREATE_USER = 5
Private Const C_CREATE_DATETIME = 6
Private Const C_UPDATE_USER = 7
Private Const C_UPDATE_DATETIME = 8

Private Const C1_COLUMN = 10
Private Const C1_EQ_TYPE_CODE = 0
Private Const C1_PR_EQ_TYPE_DESC = 1
Private Const C1_PR_EQ_IND_DESC = 2
Private Const C1_PR_RENT_TYPE_DESC = 3
Private Const C1_RATE_RENT = 4
Private Const C1_EQ_TYPE_DESC = 5
Private Const C1_PR_EQ_TYPE_CODE = 6
Private Const C1_PR_EQ_IND_CODE = 7
Private Const C1_INDEX = 8
Private Const C1_PR_RENT_TYPE_CODE = 9

Private Const C2_EQ_TYPE_CODE = 0
Private Const C2_PR_EQ_TYPE_CODE = 1
Private Const C2_PR_EQ_IND_CODE = 2
Private Const C2_PR_RENT_TYPE_CODE = 3
Private Const C2_RATE_RENT = 4
Private Const C2_EQ_TYPE_DESC = 5
Private Const C2_PR_EQ_TYPE_DESC = 6
Private Const C2_PR_EQ_IND_DESC = 7
Private Const C2_PR_RENT_TYPE_DESC = 8

Private mData(0 To C_COLUMN - 1) As String
Private mset As Boolean
Private iMode As Enum_ScrMode
Private Rent_rate_flage As Boolean
Private mDoc_no As String



Private Sub cmd1_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call SetAddSub
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmd1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub AddSubData()
On Error GoTo ErrHandle
   Dim pData(0 To C1_COLUMN - 1) As String
   pData(C1_EQ_TYPE_DESC) = txtEqTypeName.Text
   pData(C1_PR_EQ_TYPE_DESC) = txtPrEqTypeName.Text
   pData(C1_PR_EQ_IND_DESC) = txtPrEqIndTypeName.Text
   pData(C1_EQ_TYPE_CODE) = txtEqTypeCode.Text
   pData(C1_PR_EQ_TYPE_CODE) = txtPrEqType.Text
   pData(C1_PR_EQ_IND_CODE) = txtPrEqIndType.Text
   pData(C1_PR_RENT_TYPE_CODE) = Left$(cboType_Rent.List(cboType_Rent.listindex), 1)
   pData(C1_PR_RENT_TYPE_DESC) = RentTypeCode2Name(Left$(cboType_Rent.List(cboType_Rent.listindex), 1))
   pData(C1_INDEX) = pData(C1_EQ_TYPE_CODE) & "|" & pData(C1_PR_EQ_TYPE_CODE) & "|" & pData(C1_PR_EQ_IND_CODE) & "|" & pData(C1_PR_RENT_TYPE_CODE)
   pData(C1_RATE_RENT) = Replace(txtRentRate.Text, ",", "")
   Call mAgrd.Add(pData())
   mGrdData.Rebind
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddSubData")
   Err.Raise gErrhandler.LastErrNo, "AddSubData", gErrhandler.LastErrMsg
End Sub

Private Sub EditSubData()
On Error GoTo ErrHandle
   mAgrd.data(grdData.row, C1_EQ_TYPE_DESC) = txtEqTypeName.Text
   mAgrd.data(grdData.row, C1_PR_EQ_TYPE_DESC) = txtPrEqTypeName.Text
   mAgrd.data(grdData.row, C1_PR_EQ_IND_DESC) = txtPrEqIndTypeName.Text
   mAgrd.data(grdData.row, C1_EQ_TYPE_CODE) = txtEqTypeCode.Text
   mAgrd.data(grdData.row, C1_PR_EQ_TYPE_CODE) = txtPrEqType.Text
   mAgrd.data(grdData.row, C1_PR_EQ_IND_CODE) = txtPrEqIndType.Text
   mAgrd.data(grdData.row, C1_PR_RENT_TYPE_CODE) = cboType_Rent.List(cboType_Rent.listindex)
   mAgrd.data(grdData.row, C1_PR_RENT_TYPE_DESC) = RentTypeCode2Name(Left$(cboType_Rent.List(cboType_Rent.listindex), 1))
   mAgrd.data(grdData.row, C1_INDEX) = txtEqTypeName.Text & "|" & txtPrEqTypeName.Text & "|" & txtPrEqIndTypeName.Text & "|" & cboType_Rent.List(cboType_Rent.listindex)
   mAgrd.data(grdData.row, C1_RATE_RENT) = Replace(txtRentRate.Text, ",", "")
   Call mGrdData.RefreshRowIndex(grdData.row)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EditSubData")
   Err.Raise gErrhandler.LastErrNo, "EditSubData", gErrhandler.LastErrMsg
End Sub

Private Sub cmd2_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If mSubMode = Initial Then
      If Not ValidateSub Then
         GoTo BEFORE_EXIT
      End If
      Call EditSubData
   Else
      If Not ValidateSub Then
         GoTo BEFORE_EXIT
      End If
      If mSubMode = Add Then
         Call AddSubData
         grdData.row = mAgrd.ItemCount
         Call ClearSubField
         Call SetAddSub
      ElseIf mSubMode = edit Then
         Call EditSubData
         Call SetInitSub
      End If
   End If
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmd2_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmd3_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If mSubMode = Initial Then
      If MsgBox(GetMsg(Delete_Data_Confirm), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbYes Then
         Dim i As Long
         i = grdData.row
         Call mAgrd.Remove(grdData.row)
         mGrdData.Rebind
         
         If i > mAgrd.ItemCount Then
            i = mAgrd.ItemCount
         End If
         mLock.UnlockUI
         Call mGrdData.PromptForEdit(i)
         Call SetInitSub
      Else
         GoTo BEFORE_EXIT
      End If
   Else
      Call RefreshGrdData
      Call SetInitSub
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmd3_Click")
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

   mMode = Add
   Call SetButton(mMode)
   Rent_rate_flage = False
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
   Dim pErrCode As Long
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If mMode = Add Then
      mPasssearch = False
      txtCommitDoc.Text = ""
      Call ClearField
      Call ClearSubField
   Else
      If mMode <> Ready Then
         Call ClearField
         Call ClearSubField
         Call E2_LstPrivateRate(pErrCode)
      End If
   End If
   
   mMode = Initial
   Call SetButton(mMode)
   'Call SetButton(initial)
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

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   Dim pErrCode As Long
   If MsgBox(GetMsg(Delete_Data_Confirm), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbYes Then
      If Not mLock.LockUI Then
         Exit Sub
      End If
      If Not E2_DelPrivateRate(pErrCode) Then
         GoTo BEFORE_EXIT
      End If
      txtCommitDoc.Text = ""
      Call ClearField
      Call ClearSubField
      mMode = Initial
      Call SetButton(mMode)
      'Call SetButton(initial)
'   Else
'      If Not mLock.LockUI Then
'         Exit Sub
'      End If
'      GoTo BEFORE_EXIT
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then
      mLock.UnlockUI
   End If
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDelete_Click")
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

   mMode = edit
   Call SetButton(mMode)
   'Call SetButton(Edit)
   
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

Private Sub cmdEng_id_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim frm As frmEMSS129
   Set frm = New frmEMSS129
   Screen.MousePointer = vbDefault
   frm.Show vbModal
   txtEqTypeCode.Text = frm.gId
   txtEqTypeName.Text = frm.gDesc
   txtPrEqType.Text = ""
   txtPrEqTypeName.Text = ""
   Unload frm
   Set frm = Nothing
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEng_id_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Unload Me
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub cmdGroupType_Click()
On Error GoTo ErrHandle
   Dim frm As frmEMSS230
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Screen.MousePointer = vbDefault
   Set frm = New frmEMSS230
   frm.EqTypeCode = txtEqTypeCode.Text
   Load frm
   If frm.DataNotFound Then
      Unload frm
      Set frm = Nothing
      GoTo BEFORE_EXIT
   End If
   frm.Show vbModal
   If Not frm.Cancel Then
      txtEqTypeCode.Text = frm.EqTypeCode
      If Not GetEquipType Then
         GoTo BEFORE_EXIT
      End If
      txtPrEqType.Text = frm.Code
      txtPrEqTypeName.Text = frm.Desc
      Unload frm
      Set frm = Nothing
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdGroupType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function E2_LstPrivateRate(ByRef errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim rcode As Long
Dim pSASD As Long
Dim lngOutCode As Long
Dim RowCount As Long
Dim sData As String
Dim sCode As String, sName As String, sHaveLike As String
Dim sS_date As String
Dim sE_date As String
Dim tmpStatus As String
Dim pData() As String
Dim pData2(C1_COLUMN - 1) As String
Dim i As Long
Dim j As Long
Dim blnCondition As Boolean
Dim oldIndex As String
Dim pSum As Double
   E2_LstPrivateRate = False
   mAgrd.Clear
      sCode = Trim$(txtCommitDoc.Text)
      If sCode = "" Then
        GoTo BEFORE_EXIT
      End If
   blnCondition = False
   pSASD = gSASc.SASDAlloc
   If Not SASDAddVar(gSASc, pSASD, "DOC_NO", sCode) Then GoTo BEFORE_EXIT
   If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   mServiceName = "E2_LstPrivateRate"
'   rcode = gSASc.CallService(mServiceName, pSASD, CALL_SERVICE_TIMEOUT_TRANSECTION)


   If Not CallService(gSASc, "E2_LstPrivateRate", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   sData = gSASc.SASDGetValue(rcode, "RET_CODE")
   If val(sData) = RET_DATA_NOT_FOUND Then
      mGrdData.Rebind
      E2_LstPrivateRate = True
      Call GetResMsg(0, GetMsg(No_Data_Found), , vbInformation, MSG_TITLE_INFORMATION)
      GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSASc.SASDGetValue(rcode, "RET_MSG_TH")
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If

   sData = gSASc.SASDGetValue(rcode, "ROW_COUNT")
   RowCount = val(sData)

   For i = LBound(mData()) To UBound(mData)
      mData(i) = ""
   Next i
   
   mData(C_PR_RATE_ID) = gSASc.SASDGetValue(rcode, "PR_RATE_ID")
   mData(C_DOC_NO) = txtCommitDoc.Text
   mData(C_DOC_DATE) = gSASc.SASDGetValue(rcode, "DOC_DATE")
   mData(C_EFF_DATE) = gSASc.SASDGetValue(rcode, "EFF_DATE")
   mData(C_REMARK) = gSASc.SASDGetValue(rcode, "REMARK")
   mData(C_CREATE_USER) = gSASc.SASDGetValue(rcode, "CREATE_USER")
   mData(C_CREATE_DATETIME) = gSASc.SASDGetValue(rcode, "CREATE_DATETIME")
   mData(C_UPDATE_USER) = gSASc.SASDGetValue(rcode, "UPDATE_USER")
   mData(C_UPDATE_DATETIME) = gSASc.SASDGetValue(rcode, "UPDATE_DATETIME")
   
   For i = 0 To RowCount - 1
      pData = Split(SASDGetValue_Array(gSASc, rcode, "RECORD", i), "|")
      pData2(C1_EQ_TYPE_CODE) = pData(C2_EQ_TYPE_CODE)
      pData2(C1_PR_EQ_TYPE_CODE) = pData(C2_PR_EQ_TYPE_CODE)
      pData2(C1_PR_EQ_IND_CODE) = pData(C2_PR_EQ_IND_CODE)
      pData2(C1_PR_RENT_TYPE_DESC) = RentTypeCode2Name(pData(C2_PR_RENT_TYPE_CODE))
      pData2(C1_RATE_RENT) = pData(C2_RATE_RENT)
      pData2(C1_INDEX) = pData(C2_EQ_TYPE_CODE) & "|" & pData(C2_PR_EQ_TYPE_CODE) & "|" & pData(C2_PR_EQ_IND_CODE) & "|" & pData(C2_PR_RENT_TYPE_CODE)
      pData2(C1_EQ_TYPE_DESC) = pData(C2_EQ_TYPE_DESC)
      pData2(C1_PR_EQ_TYPE_DESC) = pData(C2_PR_EQ_TYPE_DESC)
      pData2(C1_PR_EQ_IND_DESC) = pData(C2_PR_EQ_IND_DESC)
      pData2(C1_PR_RENT_TYPE_CODE) = pData(C2_PR_RENT_TYPE_CODE)
      pData2(C1_PR_RENT_TYPE_CODE) = pData(C2_PR_RENT_TYPE_CODE)
      Call mAgrd.Add(pData2())
   Next
   mGrdData.Rebind
   E2_LstPrivateRate = True
   
   If Rent_rate_flage = False Then
      If Len(mData(C_PR_RATE_ID)) > 0 Then
         mPasssearch = True
         txtCommitDoc.Text = mData(C_DOC_NO)
         txtRemark.Text = mData(C_REMARK)
         mskDate(0).Text = BCDate(UserDate(mData(C_DOC_DATE), True))
         mskDate(1).Text = BCDate(UserDate(mData(C_EFF_DATE), True))
         txtCreateUser.Text = mData(C_CREATE_USER)
         txtCreateDate.Text = BCDate(UserDate(mData(C_CREATE_DATETIME), False))
         txtUpdateUser.Text = mData(C_UPDATE_USER)
         txtUpdateDate.Text = BCDate(UserDate(mData(C_UPDATE_DATETIME), False))
         
      Else
         mPasssearch = False
         Call ClearField
      End If
   End If

   If Not SASDFree(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E2_LstPrivateRate")
   Err.Raise gErrhandler.LastErrNo, "E2_LstPrivateRate", gErrhandler.LastErrMsg
End Function

Private Function E2_InsPrivateRate(ByRef errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim rcode As Long
Dim pSASD As Long
Dim sData As String
Dim sCode As String
Dim i As Long
   E2_InsPrivateRate = False
   sCode = Trim$(txtCommitDoc.Text)
   pSASD = gSASc.SASDAlloc
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", IIf(mMode = Add, "I", "U")) Then GoTo BEFORE_EXIT
   If mMode = edit Then
      If Not SASDAddVar(gSASc, pSASD, "PR_RATE_ID", mData(C_PR_RATE_ID)) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "ROWS", mAgrd.ItemCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DOC_NO", sCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DOC_DATE", Left$(DateDMY2YMD(mskDate(0).Text), 10)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "EFF_DATE", Left$(DateDMY2YMD(mskDate(1).Text), 10)) Then GoTo BEFORE_EXIT
   If Len(Trim$(txtRemark.Text)) > 0 Then
      If Not SASDAddVar(gSASc, pSASD, "REMARK", txtRemark.Text) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_CENTER", gUser.Org_Center) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_NAME", gUser.ORG_NAME) Then GoTo BEFORE_EXIT
   For i = 1 To mAgrd.ItemCount
      If Not SASDAddVar_Array(gSASc, pSASD, "EQ_TYPE_CODE", mAgrd.data(i, C1_EQ_TYPE_CODE), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "PR_EQ_TYPE_CODE", mAgrd.data(i, C1_PR_EQ_TYPE_CODE), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "PR_EQ_IND_CODE", mAgrd.data(i, C1_PR_EQ_IND_CODE), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "PR_RENT_TYPE_CODE", Left$(mAgrd.data(i, C1_PR_RENT_TYPE_CODE), 1), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "RATE_RENT", Replace(mAgrd.data(i, C1_RATE_RENT), ",", ""), i - 1) Then GoTo BEFORE_EXIT
   Next i
   If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   mServiceName = "E2_InsPrivateRate"
'   rcode = gSASc.CallService(mServiceName, pSASD, CALL_SERVICE_TIMEOUT_TRANSECTION)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If

   If Not CallService(gSASc, "E2_InsPrivateRate", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT

   sData = gSASc.SASDGetValue(rcode, "RET_CODE")
   If Not SASDShow_Return_Insert(gSASc, rcode) Then GoTo BEFORE_EXIT
   E2_InsPrivateRate = True
   If Not SASDFree(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E2_InsPrivateRate")
   Err.Raise gErrhandler.LastErrNo, "E2_InsPrivateRate", gErrhandler.LastErrMsg
End Function

Private Function E2_DelPrivateRate(ByRef errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim rcode As Long
Dim pSASD As Long
Dim sData As String
Dim sCode As String
Dim i As Long
   E2_DelPrivateRate = False
   sCode = Trim$(txtCommitDoc.Text)
   pSASD = gSASc.SASDAlloc
   
   If Not SASDAddVar(gSASc, pSASD, "PR_RATE_ID", mData(C_PR_RATE_ID)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_CENTER", gUser.Org_Center) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_NAME", gUser.ORG_NAME) Then GoTo BEFORE_EXIT
   If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   mServiceName = "E2_DelPrivateRate"
'   rcode = gSASc.CallService(mServiceName, pSASD, CALL_SERVICE_TIMEOUT_TRANSECTION)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If

   If Not CallService(gSASc, "E2_DelPrivateRate", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT

   sData = gSASc.SASDGetValue(rcode, "RET_CODE")
   If Not SASDShow_Return_Delete(gSASc, rcode) Then GoTo BEFORE_EXIT
   E2_DelPrivateRate = True
   If Not SASDFree(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E2_DelPrivateRate")
   Err.Raise gErrhandler.LastErrNo, "E2_DelPrivateRate", gErrhandler.LastErrMsg
End Function

Private Sub cmdNum_id_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim pErrCode As Long
   Dim frm As frmEMSS241
   Set frm = New frmEMSS241
   mLock.UnlockUI
   frm.Show 1
   txtCommitDoc.Text = frm.gDOC_NO
  ' mDoc_no = Frm.gDOC_NO
   If Not frm.SelectCancel Then
      If Not E2_LstPrivateRate(pErrCode) Then
         GoTo BEFORE_EXIT
      Else
         mMode = Initial
         Call SetButton(mMode)
         'Call SetButton(initial)
      End If
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdNum_id_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function Validate() As Boolean
On Error GoTo ErrHandle
   Validate = False
   If Len(Trim$(txtCommitDoc.Text)) = 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblDocNo.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtCommitDoc.enabled Then txtCommitDoc.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not Validate_Date_MaskEd(mskDate(0), lblDate1) Then
      mLock.UnlockUI
      If mskDate(0).enabled Then mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not Validate_Date_MaskEd(mskDate(1), lblDate2) Then
      mLock.UnlockUI
      If mskDate(1).enabled Then mskDate(1).SetFocus
      GoTo BEFORE_EXIT
   End If
   If mAgrd.ItemCount = 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, "รายการค่าเช่า"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   Validate = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate")
   Err.Raise gErrhandler.LastErrNo, "Validate", gErrhandler.LastErrMsg
End Function

Private Function ValidateSub() As Boolean
On Error GoTo ErrHandle
   ValidateSub = False
   If Not txtEqTypeCode.ValidateInput(lblEqTypeCode.Caption, True) Then
      GoTo BEFORE_EXIT
   End If
   If Len(txtEqTypeCode.Text) > 0 And Len(txtEqTypeName.Text) = 0 Then
      If Not GetEquipType Then
         mLock.UnlockUI
         If txtPrEqType.enabled Then txtPrEqType.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   If Not txtPrEqType.ValidateInput(lblPrEqTypeCode.Caption, True) Then
      GoTo BEFORE_EXIT
   End If
   If Len(txtPrEqType.Text) > 0 And Len(txtPrEqTypeName.Text) = 0 Then
      If Not E2_GetPrEqType Then
         mLock.UnlockUI
         If txtPrEqType.enabled Then txtPrEqType.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   If Not txtPrEqIndType.ValidateInput(lblPrEqIndType.Caption, True) Then
      GoTo BEFORE_EXIT
   End If
   If Len(txtPrEqIndType.Text) > 0 And Len(txtPrEqIndTypeName.Text) = 0 Then
      If Not E2_GetPrivateEqInd Then
         mLock.UnlockUI
         If txtPrEqIndType.enabled Then txtPrEqIndType.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Len(Trim$(txtEqTypeCode.Text)) = 0 Or Len(Trim$(txtEqTypeCode.Text)) = 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblEqTypeCode.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtEqTypeCode.enabled Then txtEqTypeCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Len(Trim$(txtPrEqType.Text)) = 0 Or Len(Trim$(txtPrEqType.Text)) = 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblPrEqTypeCode.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtPrEqType.enabled Then txtPrEqType.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Len(Trim$(txtPrEqIndType.Text)) = 0 Or Len(Trim$(txtPrEqIndTypeName.Text)) = 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblPrEqIndType.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtPrEqIndType.enabled Then txtPrEqIndType.SetFocus
      GoTo BEFORE_EXIT
   End If
   If cboType_Rent.listindex < 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblRentType.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboType_Rent.enabled Then cboType_Rent.SetFocus
      GoTo BEFORE_EXIT
   End If
   If mAgrd.FindItem(C1_INDEX, txtEqTypeCode.Text & "|" & txtPrEqType.Text & "|" & txtPrEqIndType.Text & "|" & cboType_Rent.List(cboType_Rent.listindex)) > 0 Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, lblPrEqTypeCode.Caption & "/" & lblPrEqTypeCode.Caption & "/" & lblPrEqIndType.Caption & "/" & lblRentType.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboType_Rent.enabled Then cboType_Rent.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Len(Replace(txtRentRate.Text, ",", "")) <= 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblRentRate.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtRentRate.enabled Then txtRentRate.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Len(txtPrEqIndType.Text) = 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblPrEqIndType.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtPrEqIndType.enabled Then txtPrEqIndType.SetFocus
      GoTo BEFORE_EXIT
   End If

'Dim LastRow As Long
'   LastRow = 0
'doagain:
'   LastRow = mAgrd.FindItem(C1_INDEX, txtEqTypeCode.Text & "|" & txtPrEqType.Text & "|" & txtPrEqIndType.Text & "|" & Left$(cboType_Rent.Text, 1))
'
'   If LastRow > 0 Then
'      If mSubMode = Add Then
'         Call MsgBox(GetMsg(Duplicate_Data, "ข้อมูลกำหนดค่าเช่าเครื่องจักรเอกชน"), vbExclamation, MSG_TITLE_EXCLAMATION)
'         GoTo BEFORE_EXIT
'      ElseIf mSubMode = initial And LastRow <> grdData.Row Then
'         Call MsgBox(GetMsg(Duplicate_Data, "ข้อมูลกำหนดค่าเช่าเครื่องจักรเอกชน"), vbExclamation, MSG_TITLE_EXCLAMATION)
'         GoTo BEFORE_EXIT
'      Else
'         If LastRow >= mAgrd.ItemCount Then
'            GoTo end_search
'         Else
'            LastRow = LastRow + 1
'            GoTo doagain
'         End If
'      End If
'   End If
'end_search:
Dim i As Long
   For i = 1 To mAgrd.ItemCount
      If i > 1 Then
         If mAgrd.data(i, C1_INDEX) = txtEqTypeName.Text & "|" & txtPrEqTypeName.Text & "|" & txtPrEqIndTypeName.Text & "|" & cboType_Rent.List(cboType_Rent.listindex) Then
            Call MsgBox(GetMsg(Duplicate_Data, "กำหนดค่าเช่าเครื่องจักรเอกชน"), vbExclamation, MSG_TITLE_EXCLAMATION)
            GoTo BEFORE_EXIT
         ElseIf mAgrd.data(i, C1_INDEX) = txtEqTypeCode.Text & "|" & txtPrEqType.Text & "|" & txtPrEqIndType.Text & "|" & Left$(cboType_Rent.Text, 1) Then
            If i <> grdData.RowIndex(grdData.row) Then
                Call MsgBox(GetMsg(Duplicate_Data, "กำหนดค่าเช่าเครื่องจักรเอกชน"), vbExclamation, MSG_TITLE_EXCLAMATION)
                GoTo BEFORE_EXIT
            End If
         End If
      End If
   Next i



   ValidateSub = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateSub")
   Err.Raise gErrhandler.LastErrNo, "ValidateSub", gErrhandler.LastErrMsg
End Function

Private Sub cmdRent_Rate_Click()
On Error GoTo ErrHandle
Dim pErrCode As Long
Dim frm As frmEMSS241
Dim tempComitDoc As String
   If Not mLock.LockUI Then
      Exit Sub
   End If
   tempComitDoc = txtCommitDoc.Text
   Set frm = New frmEMSS241
   mMode = Add
   Rent_rate_flage = True
   mLock.UnlockUI
   frm.Show 1
  txtCommitDoc.Text = frm.gDOC_NO
   If Not frm.SelectCancel Then
      If Not E2_LstPrivateRate(pErrCode) Then
         Rent_rate_flage = False
         GoTo BEFORE_EXIT
      End If
    End If
   
   mMode = Ready
   Call SetButton(mMode)
   mMode = Add
   If tempComitDoc = "" Then
      txtCommitDoc.Text = ""
   Else
      txtCommitDoc.Text = tempComitDoc
   End If
   cmdEdit.Visible = False
   Rent_rate_flage = False
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdRent_Rate_Click")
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
   Dim pErrCode As Long
   If Not Validate Then
      GoTo BEFORE_EXIT
   End If
   Select Case mMode
      Case Add
         If Not E2_InsPrivateRate(pErrCode) Then
            GoTo BEFORE_EXIT
         End If
      Case edit
         If Not E2_InsPrivateRate(pErrCode) Then
            GoTo BEFORE_EXIT
         End If
   End Select
   If Not E2_LstPrivateRate(pErrCode) Then
      GoTo BEFORE_EXIT
   Else
      mMode = Initial
      Call SetButton(mMode)
      'cAll SetButton(initial)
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
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim pErrCode As Long
   Dim frm As frmEMSS241
   Set frm = New frmEMSS241
   mLock.UnlockUI
   frm.Show 1
   txtCommitDoc.Text = frm.gDOC_NO
   If Not frm.SelectCancel Then
      If Not E2_LstPrivateRate(pErrCode) Then
         GoTo BEFORE_EXIT
      Else
         mMode = Initial
         Call SetButton(mMode)
         'Call SetButton(initial)
      End If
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

Private Sub cmdState_Click()
On Error GoTo ErrHandle
   Dim frm As frmEMSS231
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Screen.MousePointer = vbDefault
   Set frm = New frmEMSS231
   Load frm
   If Len(Trim$(txtPrEqType.Text)) > 0 Then
      frm.PrEqTypeCode = txtPrEqType.Text
   End If
   frm.EqTypeCode = txtEqTypeCode.Text
   If Not frm.NotFound Then
      frm.Show vbModal
      If Not frm.Cancel Then
         
         txtPrEqType.Text = frm.PrEqTypeCode
         If Trim$(txtPrEqType.Text) <> "" Then
            Call E2_GetPrEqType
         End If
         txtPrEqIndType.Text = frm.Code
         txtPrEqIndTypeName.Text = frm.Desc
      End If
   End If
   Unload frm
   Set frm = Nothing

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdState_Click")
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
   If Not mset Then
      mset = True
      mLock.UnlockUI
      txtCommitDoc.enabled = True:  txtCommitDoc.SetFocus
   End If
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

   mPasssearch = False
   
   Set mAgrd = New CgrdArray
   Set mGrdData = New CGridEX
   Call Grid_Init_Default(grdData, False, True, True)
   Call mAgrd.init(C1_COLUMN)
   Call mGrdData.InitObject(grdData, mAgrd, , True)
   mGrdData.AutoSortColumn = False
   mGrdData.NotColumnResize = True
   Call mGrdData.Prompt_Clear
   mSCREEN_NO = SCREEN_ID
   Me.tag = mSCREEN_NO
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdNum_id.tag = "SEARCH"
   cmdRent_Rate.tag = "RENT_RATE"
   
   Call SetTagPermission(Me)
   grdData.Columns(C1_RATE_RENT + 1).TextAlignment = jgexAlignRight
   
   mGrdData.ColumnFormat(C1_RATE_RENT + 1) = cfNumberFloat
   cmdDate(0).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(1).Picture = LoadResPicture("CALENDAR", 0)
   Call InitForm_Style(Me, True, True)
   mMode = Initial
   Call SetButton(mMode)
   'Call SetButton(initial)
   Call SetCombotype_Rent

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
Private Sub SetCombotype_Rent()
   
   With cboType_Rent
      .AddItem "A" & Space(3) & ": รายปี"
      .AddItem "M" & Space(3) & ": รายเดือน"
      .AddItem "D" & Space(3) & ": รายวัน"
      .AddItem "H" & Space(3) & ": รายชั่วโมง"
   End With
   
End Sub

Private Function RentTypeCode2Name(pCode As String) As String
   
   Select Case pCode
      Case "A"
         RentTypeCode2Name = "รายปี"
      Case "M"
         RentTypeCode2Name = "รายเดือน"
      Case "D"
         RentTypeCode2Name = "รายวัน"
      Case "H"
         RentTypeCode2Name = "รายชั่วโมง"
   End Select
End Function

Private Sub SetInitSub()
On Error GoTo ErrHandle
   Dim peditable As Boolean
   mSubMode = Initial
   If mAgrd.ItemCount = 0 Then
      peditable = False
   Else
      peditable = True
   End If
   grdData.enabled = IIf(mMode = Initial, False, peditable)
   txtEqTypeCode.enabled = IIf(mMode = Initial, False, peditable)
   cmdEng_id.enabled = IIf(mMode = Initial, False, peditable)
   txtPrEqType.enabled = IIf(mMode = Initial, False, peditable)
   cmdGroupType.enabled = IIf(mMode = Initial, False, peditable)
   txtPrEqIndType.enabled = IIf(mMode = Initial, False, peditable)
   cmdState.enabled = IIf(mMode = Initial, False, peditable)
   cboType_Rent.enabled = IIf(mMode = Initial, False, peditable)
   txtRentRate.enabled = IIf(mMode = Initial, False, peditable)
   If mMode <> Initial Then
      cmd1.enabled = IIf(mMode = Initial, False, True)
      If mAgrd.ItemCount = 0 Then
         cmd2.enabled = False
         cmd3.enabled = False
      Else
         cmd2.enabled = IIf(mMode = Initial, False, peditable)
         cmd3.enabled = IIf(mMode = Initial, False, peditable)
      End If
   Else
      cmd1.enabled = False
      cmd2.enabled = False
      cmd3.enabled = False
   End If
   cmd2.Caption = "แก้ไขรายการ"
   cmd3.Caption = "ลบรายการ"
            
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetInitSub")
   Err.Raise gErrhandler.LastErrNo, "SetInitSub", gErrhandler.LastErrMsg
End Sub

Private Sub SetAddSub()
On Error GoTo ErrHandle
   mSubMode = Add
   Call ClearSubField
   grdData.enabled = False
   txtEqTypeCode.enabled = True
   cmdEng_id.enabled = True
   txtPrEqType.enabled = True
   cmdGroupType.enabled = True
   txtPrEqIndType.enabled = True
   cmdState.enabled = True
   cboType_Rent.enabled = True
   txtRentRate.enabled = True
   cmd1.enabled = False
   cmd2.enabled = True
   cmd2.Caption = "บันทึกรายการ"
   cmd3.enabled = True
   cmd3.Caption = "ยกเลิกรายการ"
   mLock.UnlockUI
   If txtEqTypeCode.enabled Then txtEqTypeCode.SetFocus
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetAddSub")
   Err.Raise gErrhandler.LastErrNo, "SetAddSub", gErrhandler.LastErrMsg
End Sub

Private Sub SetEditSub()
On Error GoTo ErrHandle
   mSubMode = edit
   grdData.enabled = False
   txtEqTypeCode.enabled = True
   cmdEng_id.enabled = True
   txtPrEqType.enabled = True
   cmdGroupType.enabled = True
   txtPrEqIndType.enabled = True
   cmdState.enabled = True
   cboType_Rent.enabled = True
   txtRentRate.enabled = True
   cmd1.enabled = False
   cmd2.Caption = "บันทึกรายการ"
   cmd3.Caption = "ยกเลิกรายการ"
            
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetEditSub")
   Err.Raise gErrhandler.LastErrNo, "SetEditSub", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle
   mPasssearch = False
   mskDate(0).Text = "__/__/____"
   mskDate(1).Text = "__/__/____"
   txtRemark.Text = ""
   mAgrd.Clear
   mGrdData.Rebind
   txtCreateDate.Text = ""
   txtCreateUser.Text = ""
   txtUpdateDate.Text = ""
   txtUpdateUser.Text = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub ClearSubField()
On Error GoTo ErrHandle
   txtEqTypeCode.Text = ""
   txtEqTypeName.Text = ""
   txtPrEqType.Text = ""
   txtPrEqTypeName.Text = ""
   txtPrEqIndType.Text = ""
   txtPrEqIndTypeName.Text = ""
   cboType_Rent.listindex = -1
   txtRentRate.Text = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearSubField")
   Err.Raise gErrhandler.LastErrNo, "ClearSubField", gErrhandler.LastErrMsg
End Sub

Private Sub SetButton(p_iActMode As Enum_ScrMode)
   mMode = p_iActMode
   With frmEMSS208
   
      .cmdAdd.Top = 6740
      .cmdEdit.Top = 6740
      .cmdDelete.Top = 6740
      .cmdSave.Top = 6740
      .cmdCancel.Top = 6740
      .cmdSearch.Top = 6740
      .cmdSave.Top = 6740
      .cmdExit.Top = 6740
      .cmdRent_Rate.Top = 6740
      
      
      Select Case p_iActMode
      
         Case Initial
            
            .cmdAdd.enabled = True
            .cmdEdit.enabled = True
            .cmdDelete.enabled = True
            .cmdSave.enabled = True
            .cmdCancel.enabled = True
            .cmdSearch.enabled = True
            
            .cmdAdd.Visible = True
            
            .cmdEdit.Visible = mPasssearch
            .cmdDelete.Visible = mPasssearch
            .cmdSearch.Visible = True
            .cmdCancel.Visible = False
            .cmdSave.Visible = False
            .cmdExit.enabled = True
            .cmdExit.Visible = True
            .cmdRent_Rate.Left = 7460 '7560
            .cmdSave.Left = 8940
            .cmdCancel.Left = 10320
            .cmdExit.Left = 10320
            
            cmdRent_Rate.Visible = False
            mskDate(0).enabled = False
            cmdDate(0).enabled = False
            mskDate(1).enabled = False
            cmdDate(1).enabled = False
            txtRemark.enabled = False
            Call SetInitSub
            Call SetMode(Me, IIf(mPasssearch, Ready, Initial))
            'txtCommitDoc.Enabled = cmdSearch.Enabled
            'cmdNum_id.Enabled = cmdSearch.Enabled
            cmdNum_id.enabled = cBoolTag(cmdNum_id.tag) 'True
            If Me.Visible Then
               mLock.UnlockUI
               txtCommitDoc.enabled = True: txtCommitDoc.SetFocus
            End If
         Case Add
         
            .cmdAdd.enabled = False
            .cmdEdit.enabled = False
            .cmdDelete.enabled = False
            .cmdSave.enabled = True
            .cmdCancel.enabled = True
            
            .cmdRent_Rate.Visible = True
            .cmdAdd.Visible = True
            .cmdEdit.Visible = False
            .cmdDelete.Visible = False
            .cmdSearch.Visible = False
            .cmdCancel.Visible = True
            .cmdSave.Visible = True
            
            .cmdExit.enabled = False
            .cmdExit.Visible = False
            .cmdCancel.Left = 10320
            .cmdSave.Left = 8940
            .cmdRent_Rate.Left = 7460 '7560
            txtCommitDoc.Text = ""
            Call ClearField
            Call ClearSubField
            mskDate(0).enabled = True
            cmdDate(0).enabled = True
            mskDate(1).enabled = True
            cmdDate(1).enabled = True
            txtRemark.enabled = True
            mLock.UnlockUI
            If txtCommitDoc.enabled Then txtCommitDoc.SetFocus
            cmdNum_id.enabled = False
            Call SetInitSub
         Case edit
            .cmdNum_id.enabled = False
            .cmdAdd.enabled = False
            .cmdEdit.enabled = False
            .cmdDelete.enabled = False
            .cmdSave.enabled = True
            .cmdCancel.enabled = True
            
            .cmdAdd.Visible = False
            .cmdEdit.Visible = True
            .cmdDelete.Visible = False
            .cmdSearch.Visible = False
            .cmdCancel.Visible = True
            .cmdSave.Visible = True
            .cmdExit.Visible = False
            .cmdCancel.Left = 10320
            .cmdSave.Left = 8940
            mskDate(0).enabled = True
            cmdDate(0).enabled = True
            mskDate(1).enabled = True
            cmdDate(1).enabled = True
            txtRemark.enabled = True
            Call SetInitSub
            mLock.UnlockUI
            If txtCommitDoc.enabled Then txtCommitDoc.SetFocus
         Case Ready
            .cmdNum_id.enabled = False
            .cmdAdd.enabled = False
            .cmdEdit.enabled = False
            .cmdDelete.enabled = False
            .cmdSave.enabled = True
            .cmdCancel.enabled = True
            
            .cmdAdd.Visible = True
            .cmdEdit.Visible = False
            .cmdDelete.Visible = False
            .cmdSearch.Visible = False
            .cmdCancel.Visible = True
            .cmdSave.Visible = True
            .cmdExit.Visible = False
            .cmdCancel.Left = 10320
            .cmdSave.Left = 8940
            .cmdRent_Rate.Left = 7460 '7560
            cmdRent_Rate.Visible = True
            mskDate(0).enabled = True
            cmdDate(0).enabled = True
            mskDate(1).enabled = True
            cmdDate(1).enabled = True
            txtRemark.enabled = True
            Call SetInitSub
            mLock.UnlockUI
            cmdNum_id.enabled = cBoolTag(cmdNum_id.tag) 'True
            If txtCommitDoc.enabled Then txtCommitDoc.SetFocus
      End Select
   End With
   
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set mLock = Nothing
   Set mAgrd = Nothing
   Set mGrdData = Nothing
   Set frmEMSS208 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Sub MoveDataRentType(pType As String)
On Error GoTo ErrHandle
   Dim i As Long
   For i = 0 To cboType_Rent.ListCount - 1
      If Left$(cboType_Rent.List(i), 1) = Left$(pType, 1) Then
         cboType_Rent.listindex = i
      End If
   Next i
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MoveDataRentType")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub RefreshGrdData()
   If grdData.row > 0 Then
      txtEqTypeCode.Text = mAgrd.data(grdData.row, C1_EQ_TYPE_CODE)
      txtEqTypeName.Text = mAgrd.data(grdData.row, C1_EQ_TYPE_DESC)
      txtPrEqType.Text = mAgrd.data(grdData.row, C1_PR_EQ_TYPE_CODE)
      txtPrEqTypeName.Text = mAgrd.data(grdData.row, C1_PR_EQ_TYPE_DESC)
      txtPrEqIndType.Text = mAgrd.data(grdData.row, C1_PR_EQ_IND_CODE)
      txtPrEqIndTypeName.Text = mAgrd.data(grdData.row, C1_PR_EQ_IND_DESC)
      Call MoveDataRentType(mAgrd.data(grdData.row, C1_PR_RENT_TYPE_CODE))
      txtRentRate.Text = Format_Number(val(mAgrd.data(grdData.row, C1_RATE_RENT)))
   Else
      Call ClearSubField
   End If
End Sub

Private Sub grdData_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle

   Call RefreshGrdData
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_Change(Index As Integer)
   mskDate(Index).SelStart = 0
   mskDate(Index).SelLength = Len(mskDate(Index).Text)
End Sub

Private Sub txtCommitDoc_Change()
On Error GoTo ErrHandle
      
    If mMode = Add Or mMode = edit Then
      GoTo BEFORE_EXIT
   Else
      Call ClearField
      Call ClearSubField
      mMode = Initial
      Call SetButton(mMode)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCommitDoc_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtCommitDoc_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim pErrCode As Long
   If KeyAscii = 13 Then
      If Not CheckKeyDown_Permission(cmdNum_id.tag, KeyAscii) Then GoTo BEFORE_EXIT
   End If
   
   If mMode = Initial And KeyAscii = vbKeyReturn Then
      If Len(txtCommitDoc.Text) = 0 Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblDocNo.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtCommitDoc.enabled Then txtCommitDoc.SetFocus
         GoTo BEFORE_EXIT
      End If
      If Not E2_LstPrivateRate(pErrCode) Then
         GoTo BEFORE_EXIT
      End If
      If mAgrd.ItemCount = 0 Then
         Call ClearField
         Call ClearSubField
      End If
      mMode = Initial
      Call SetButton(mMode)
      'Call SetButton(initial)
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtCommitDoc_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub txtEqTypeCode_Change()
On Error GoTo ErrHandle
   If mOldEqTypeCode <> txtEqTypeCode.Text Then
      mOldEqTypeCode = txtEqTypeCode.Text
      txtEqTypeName.Text = ""
      If mOldPrEqType <> txtPrEqType.Text Then
         mOldPrEqType = txtPrEqType.Text
         txtPrEqType.Text = ""
         txtPrEqTypeName.Text = ""
      End If
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEqTypeCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function GetEquipType() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim sCode As String
Dim sOutput As String

   GetEquipType = False

   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   sCode = Trim$(txtEqTypeCode.Text)
   'input Data
   If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE", sCode) Then GoTo BEFORE_EXIT
   
   If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E1_GetEquipType", pSASD, CALL_SERVICE_TIMEOUT)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , gSASc.GetLastError, vbExclamation, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If

   If Not CallService(gSASc, "E1_GetEquipType", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   sData = gSASc.SASDGetValue(rcode, "RET_CODE")
   If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT

   'Output Data
   If gSASc.SASDGetValue(rcode, "STATUS") <> "Y" Then
      Call MsgBox("รหัสเครื่องจักรกลดังกล่าวไม่ได้ใช้งานแล้ว", vbCritical, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   sOutput = gSASc.SASDGetValue(rcode, "EQ_TYPE_NAME")
   txtEqTypeName.Text = gSASc.SASDGetValue(rcode, "EQ_TYPE_NAME")
   GetEquipType = True

   Call gSASc.SASDFree(pSASD)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetEquipType")
   Err.Raise gErrhandler.LastErrNo, "GetEquipType", gErrhandler.LastErrMsg
End Function

Private Sub txtEqTypeCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If KeyAscii = vbKeyReturn Then
      If Not txtEqTypeCode.ValidateInput("รหัสเครื่องจักร", True) Then
         GoTo BEFORE_EXIT
      End If
      Call GetEquipType
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtProdNo_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function E2_GetPrEqType() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim sCode As String
Dim sOutput As String
Dim i As Long
Dim pData() As String
   E2_GetPrEqType = False
   pSASD = gSASc.SASDAlloc
         
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   sCode = Trim$(txtEqTypeCode.Text)
   'input Data

   If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE", txtEqTypeCode.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "PR_EQ_TYPE_CODE", txtPrEqType.Text) Then GoTo BEFORE_EXIT
   
   If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E2_GetPrEqType", pSASD, CALL_SERVICE_TIMEOUT)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , gSASc.GetLastError, vbExclamation, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If

   If Not CallService(gSASc, "E2_GetPrEqType", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   sData = gSASc.SASDGetValue(rcode, "RET_CODE")
   If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT

   'Output Data
   If gSASc.SASDGetValue(rcode, "STATUS") <> "Y" Then
      Call MsgBox("รหัสกลุ่มประเภทเครื่องจักรกลดังกล่าวไม่ได้ใช้งานแล้ว", vbCritical, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   txtPrEqTypeName.Text = gSASc.SASDGetValue(rcode, "PR_EQ_TYPE_NAME")
   E2_GetPrEqType = True
   Call gSASc.SASDFree(pSASD)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E2_GetPrEqType")
   Err.Raise gErrhandler.LastErrNo, "E2_GetPrEqType", gErrhandler.LastErrMsg
End Function

Private Function E2_GetPrivateEqInd() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim sCode As String
Dim sOutput As String
Dim i As Long
Dim pData() As String
    E2_GetPrivateEqInd = False
   pSASD = gSASc.SASDAlloc
         
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   sCode = Trim$(txtEqTypeCode.Text)
   'input Data

   If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE", txtEqTypeCode.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "PR_EQ_TYPE_CODE", txtPrEqType.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "PR_EQ_IND_CODE", txtPrEqIndType.Text) Then GoTo BEFORE_EXIT
   
   If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E2_GetPrivateEqInd", pSASD, CALL_SERVICE_TIMEOUT)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , gSASc.GetLastError, vbExclamation, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If

   If Not CallService(gSASc, "E2_GetPrivateEqInd", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   sData = gSASc.SASDGetValue(rcode, "RET_CODE")
   If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT

   'Output Data
   If gSASc.SASDGetValue(rcode, "STATUS") <> "Y" Then
      Call MsgBox("รหัสกลุ่มสภาพเครื่องจักรกลดังกล่าวไม่ได้ใช้งานแล้ว", vbCritical, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtPrEqIndType.enabled Then txtPrEqIndType.SetFocus
      GoTo BEFORE_EXIT
   End If
   txtPrEqIndTypeName.Text = gSASc.SASDGetValue(rcode, "PR_EQ_IND_NAME")
    E2_GetPrivateEqInd = True
   Call gSASc.SASDFree(pSASD)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "E2_GetPrivateEqInd")
   Err.Raise gErrhandler.LastErrNo, "   E2_GetPrivateEqInd", gErrhandler.LastErrMsg
End Function

Private Sub txtPrEqIndType_Change()
On Error GoTo ErrHandle

   If mOldPrEqIndTypeCode <> txtPrEqIndType.Text Then
      mOldPrEqIndTypeCode = txtPrEqIndType.Text
      txtPrEqIndTypeName.Text = ""
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPrEqIndType_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPrEqIndType_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If KeyCode = vbKeyReturn Then
      If Not txtEqTypeCode.ValidateInput(lblEqTypeCode.Caption, True) Then
         GoTo BEFORE_EXIT
      End If
      If Not txtPrEqType.ValidateInput(lblPrEqTypeCode.Caption, True) Then
         GoTo BEFORE_EXIT
      End If
      
      If Len(txtEqTypeName.Text) = 0 Then
         Call GetEquipType
      End If
      
      If Len(txtPrEqTypeName.Text) = 0 Then
         If Not E2_GetPrEqType Then
            GoTo BEFORE_EXIT
         End If
      End If
   
      If Len(Trim$(txtPrEqIndTypeName.Text)) > 0 Then
         If Not E2_GetPrivateEqInd Then
            GoTo BEFORE_EXIT
         End If
      End If
         
      Call E2_GetPrivateEqInd
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtPrEqIndType_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPrEqType_Change()
On Error GoTo ErrHandle
   txtPrEqTypeName.Text = ""
   txtPrEqIndType.Text = ""
   txtPrEqIndTypeName.Text = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPrEqType_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPrEqType_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If KeyAscii = vbKeyReturn Then
      If Not txtEqTypeCode.ValidateInput(lblEqTypeCode.Caption, True) Then
         GoTo BEFORE_EXIT
      End If
      If Not txtPrEqType.ValidateInput(lblPrEqTypeCode.Caption, True) Then
         GoTo BEFORE_EXIT
      End If
      If Len(txtEqTypeName.Text) = 0 Then
         Call GetEquipType
      End If
         
      Call E2_GetPrEqType
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtPrEqType_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtRentRate_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtRentRate)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRentRate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRentRate_LostFocus()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Trim$(txtRentRate.Text) = "" Then GoTo BEFORE_EXIT
   txtRentRate.Text = Format_Number(txtRentRate.Text, 2, True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRentRate_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
