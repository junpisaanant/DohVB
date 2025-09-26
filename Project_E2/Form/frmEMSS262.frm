VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS262 
   BackColor       =   &H80000014&
   BorderStyle     =   0  'None
   ClientHeight    =   7425
   ClientLeft      =   225
   ClientTop       =   810
   ClientWidth     =   11940
   LinkTopic       =   "Form1"
   ScaleHeight     =   7425
   ScaleWidth      =   11940
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdExportFile 
      Caption         =   "นำลงไฟล์"
      Height          =   375
      Left            =   6660
      TabIndex        =   54
      Top             =   6720
      Width           =   1065
   End
   Begin VB.CommandButton cmdImportFile 
      Caption         =   "นำเข้าไฟล์"
      Height          =   375
      Left            =   5550
      TabIndex        =   53
      Top             =   6720
      Width           =   1065
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   4440
      TabIndex        =   24
      Top             =   6720
      Width           =   1065
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   3330
      TabIndex        =   23
      Top             =   6720
      Width           =   1065
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   7590
      TabIndex        =   27
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2220
      TabIndex        =   22
      Top             =   6720
      Width           =   1065
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1110
      TabIndex        =   21
      Top             =   6720
      Width           =   1065
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   20
      Top             =   6720
      Width           =   1065
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   29
      Top             =   6720
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6795
      Left            =   0
      TabIndex        =   26
      Top             =   -90
      Width           =   11715
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   1
         Left            =   9300
         Style           =   1  'Graphical
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   180
         Width           =   315
      End
      Begin VB.CommandButton cmdDocNo 
         Caption         =   "..."
         Height          =   300
         Left            =   3960
         Style           =   1  'Graphical
         TabIndex        =   1
         TabStop         =   0   'False
         Top             =   180
         Width           =   315
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         Height          =   1950
         Left            =   285
         TabIndex        =   41
         Top             =   4455
         Width           =   10995
         Begin VB.CommandButton cmdDetailCancel 
            Caption         =   "ยกเลิกรายการ"
            Height          =   300
            Left            =   7800
            TabIndex        =   19
            Top             =   1020
            Width           =   1335
         End
         Begin VB.CommandButton cmdDetailSave 
            Caption         =   "บันทึกรายการ"
            Height          =   300
            Left            =   7800
            TabIndex        =   18
            Top             =   660
            Width           =   1335
         End
         Begin VB.ComboBox cboRentType 
            Height          =   315
            ItemData        =   "frmEMSS262.frx":0000
            Left            =   1740
            List            =   "frmEMSS262.frx":0010
            TabIndex        =   12
            Top             =   1020
            Width           =   2115
         End
         Begin VB.CommandButton cmdDetailAdd 
            Caption         =   "เพิ่มรายการ"
            Height          =   300
            Left            =   9345
            TabIndex        =   15
            Top             =   300
            Width           =   1335
         End
         Begin VB.CommandButton cmdDetailEdit 
            Caption         =   "แก้ไขรายการ"
            Height          =   300
            Left            =   9360
            TabIndex        =   16
            Top             =   660
            Width           =   1335
         End
         Begin VB.CommandButton cmdEqType 
            Caption         =   "..."
            Height          =   300
            Left            =   2520
            Style           =   1  'Graphical
            TabIndex        =   9
            TabStop         =   0   'False
            Top             =   300
            Width           =   315
         End
         Begin VB.CommandButton cmdDetailDel 
            Caption         =   "ลบรายการ"
            Height          =   300
            Left            =   9360
            TabIndex        =   17
            Top             =   1020
            Width           =   1335
         End
         Begin VB.CommandButton cmdRentGroup 
            Caption         =   "..."
            Height          =   300
            Left            =   2520
            Style           =   1  'Graphical
            TabIndex        =   11
            TabStop         =   0   'False
            Top             =   660
            Width           =   315
         End
         Begin EMS.SmartTextBox txtEqTypeCode 
            Height          =   315
            Left            =   1740
            TabIndex        =   8
            Top             =   300
            Width           =   735
            _ExtentX        =   1296
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   2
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
         Begin EMS.SmartTextBox txtRateInAmt 
            Height          =   315
            Left            =   1740
            TabIndex        =   13
            Top             =   1380
            Width           =   1320
            _ExtentX        =   2328
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   2
            MaxValue        =   1000000000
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
         Begin EMS.SmartTextBox txtEqTypeName 
            Height          =   315
            Left            =   2880
            TabIndex        =   42
            TabStop         =   0   'False
            Top             =   300
            Width           =   4815
            _ExtentX        =   8493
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
         Begin EMS.SmartTextBox txtRentGroupCode 
            Height          =   315
            Left            =   1740
            TabIndex        =   10
            Top             =   660
            Width           =   735
            _ExtentX        =   1296
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   2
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
         Begin EMS.SmartTextBox txtRentGroupName 
            Height          =   315
            Left            =   2880
            TabIndex        =   46
            TabStop         =   0   'False
            Top             =   660
            Width           =   4815
            _ExtentX        =   8493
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
         Begin EMS.SmartTextBox txtRateOutAmt 
            Height          =   315
            Left            =   5640
            TabIndex        =   14
            Top             =   1395
            Width           =   1560
            _ExtentX        =   2752
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   2
            MaxValue        =   1000000000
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
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "บาท"
            Height          =   195
            Left            =   3120
            TabIndex        =   52
            Top             =   1440
            Width           =   285
         End
         Begin VB.Label Label13 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "บาท"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   7320
            TabIndex        =   49
            Top             =   1440
            Width           =   285
         End
         Begin VB.Label lblRateOutAmt 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "อัตรานอกกรมทางหลวง"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   3915
            TabIndex        =   48
            Top             =   1440
            Width           =   1590
         End
         Begin VB.Label lblRentType 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประเภทค่าเช่า"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   645
            TabIndex        =   47
            Top             =   1050
            Width           =   990
         End
         Begin VB.Label lblEqType 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รหัสเครื่องจักรกล"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   450
            TabIndex        =   45
            Top             =   300
            Width           =   1200
         End
         Begin VB.Label lblRateInAmt 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "อัตรากรมทางหลวง"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   375
            TabIndex        =   44
            Top             =   1440
            Width           =   1275
         End
         Begin VB.Label lblRentGroup 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "กลุ่มเครื่องจักรกล"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   420
            TabIndex        =   43
            Top             =   660
            Width           =   1215
         End
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   6420
         Style           =   1  'Graphical
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   180
         Width           =   315
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   315
         Left            =   60
         TabIndex        =   30
         Top             =   6420
         Width           =   11535
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   840
            TabIndex        =   31
            TabStop         =   0   'False
            Top             =   0
            Width           =   1995
            _ExtentX        =   3519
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
         Begin EMS.SmartTextBox txtCreateDate 
            Height          =   315
            Left            =   3900
            TabIndex        =   32
            TabStop         =   0   'False
            Top             =   0
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   556
            Alignment       =   2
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
         Begin EMS.SmartTextBox txtUpdateUser 
            Height          =   315
            Left            =   6600
            TabIndex        =   33
            TabStop         =   0   'False
            Top             =   0
            Width           =   1875
            _ExtentX        =   3307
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
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9600
            TabIndex        =   34
            TabStop         =   0   'False
            Top             =   0
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   556
            Alignment       =   2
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
         Begin VB.Label Label6 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5880
            TabIndex        =   38
            Top             =   0
            Width           =   735
         End
         Begin VB.Label Label5 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8640
            TabIndex        =   37
            Top             =   0
            Width           =   915
         End
         Begin VB.Label Label4 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   3240
            TabIndex        =   36
            Top             =   0
            Width           =   855
         End
         Begin VB.Label Label2 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Index           =   0
            Left            =   300
            TabIndex        =   35
            Top             =   0
            Width           =   555
         End
      End
      Begin EMS.SmartTextBox txtDocNo 
         Height          =   315
         Left            =   1740
         TabIndex        =   0
         Top             =   180
         Width           =   2190
         _ExtentX        =   3863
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
      Begin GridEX20.GridEX GridEX1 
         Height          =   3555
         Left            =   300
         TabIndex        =   7
         Top             =   915
         Width           =   10995
         _ExtentX        =   19394
         _ExtentY        =   6271
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         PreviewRowLines =   3
         HeaderStyle     =   2
         MethodHoldFields=   -1  'True
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         RowHeaders      =   -1  'True
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         ColumnsCount    =   5
         Column(1)       =   "frmEMSS262.frx":0020
         Column(2)       =   "frmEMSS262.frx":0194
         Column(3)       =   "frmEMSS262.frx":02E4
         Column(4)       =   "frmEMSS262.frx":0420
         Column(5)       =   "frmEMSS262.frx":0580
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmEMSS262.frx":0710
         FormatStyle(2)  =   "frmEMSS262.frx":07F0
         FormatStyle(3)  =   "frmEMSS262.frx":094C
         FormatStyle(4)  =   "frmEMSS262.frx":09FC
         FormatStyle(5)  =   "frmEMSS262.frx":0AB0
         FormatStyle(6)  =   "frmEMSS262.frx":0B88
         FormatStyle(7)  =   "frmEMSS262.frx":0C40
         ImageCount      =   0
         PrinterProperties=   "frmEMSS262.frx":0C60
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   0
         Left            =   5265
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   1
         Left            =   8145
         TabIndex        =   4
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
      Begin EMS.SmartTextBox txtRemark 
         Height          =   315
         Left            =   1740
         TabIndex        =   6
         Top             =   540
         Width           =   7900
         _ExtentX        =   13944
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
      Begin VB.Label lblRemark 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000014&
         Caption         =   "หมายเหตุ"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   315
         TabIndex        =   51
         Top             =   585
         Width           =   1305
      End
      Begin VB.Label lblEffDate 
         BackColor       =   &H80000014&
         Caption         =   "วันที่เริ่มใช้"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Index           =   2
         Left            =   7290
         TabIndex        =   50
         Top             =   240
         Width           =   825
      End
      Begin VB.Label lblDocNo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000014&
         Caption         =   "เลขที่หนังสืออนุมัติ"
         ForeColor       =   &H000000FF&
         Height          =   255
         Left            =   330
         TabIndex        =   40
         Top             =   240
         Width           =   1305
      End
      Begin VB.Label lblDocDate 
         BackColor       =   &H80000014&
         Caption         =   "ลงวันที่"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Index           =   1
         Left            =   4680
         TabIndex        =   39
         Top             =   240
         Width           =   555
      End
   End
   Begin VB.CommandButton cmdLastRate 
      Caption         =   "แสดงอัตราล่าสุด"
      Height          =   375
      Left            =   7590
      TabIndex        =   25
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   9000
      TabIndex        =   28
      Top             =   6720
      Width           =   1335
   End
End
Attribute VB_Name = "frmEMSS262"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS262"
Private Const SCREEN_ID = "EMSS262"
Private Const TITLE_NAME = "บัญชีอัตราพนักงานขับ/ควบคุม"
Private mSCREEN_NO As String
Private iMode As Enum_ScrMode
Private mClsReport As clsReport
Private mErrCode As Long
Private Const FilterPic = "CSV (*.csv)|*.csv|Text (*.txt)|*.txt"

Private mlRowCount As Long
Private mVarData As Variant
Private mRentType() As String
Private mGridEX As CGridEX
Private mArray As CgrdArray
Private mArrayForEmportFile As CgrdArray
Private mRateDrvID As String
Private mDocNo As String
Private mOldDocNo As String
Private mDOH_NO As String
Private mEqTypeNameTmp As String
Private mRentGroupNameTmp As String
Private mSYS_DATE As String

Private Const CONST_COL_NAME_1 = "รหัสเครื่องจักรกล"
Private Const CONST_COL_NAME_2 = "รหัสกลุ่มเครื่องจักรกล"
Private Const CONST_COL_NAME_3 = "ชื่อกลุ่มเครื่องจักรกล"
Private Const CONST_COL_NAME_4 = "ประเภทค่าเช่า"
Private Const CONST_COL_NAME_5 = "อัตรากรมทางหลวง"
Private Const CONST_COL_NAME_6 = "อัตรานอกกรมทางหลวง"

'Private Const CONST_COL_COUNT_FOR_IMPORT_FILE = 5
Private Const CONST_COL_COUNT_FOR_EXPORT_FILE = 6

Private Const CONST_COL_COUNT = 12

Private Const CONST_EQ_TYPE_CODE_AND_RENT_GROUP_CODE = 0
Private Const CONST_RENT_GROUP_NAME = 1
Private Const CONST_RENT_TYPE_NAME = 2
Private Const CONST_RATE_IN_AMT = 3
Private Const CONST_RATE_OUT_AMT = 4
Private Const CONST_RATE_DRV_ID_TMP = 5
Private Const CONST_RATE_DRV_D_ID_TMP = 6
Private Const CONST_EQ_TYPE_CODE_TMP = 7
Private Const CONST_EQ_TYPE_NAME_TMP = 8
Private Const CONST_RENT_GROUP_CODE_TMP = 9
Private Const CONST_RENT_GROUP_NAME_TMP = 10
Private Const CONST_RENT_TYPE_CODE_TMP = 11

Private mEQ_TYPE_CODE_OLD As String
Private mEQ_TYPE_NAME_OLD As String
Private mRENT_GROUP_CODE_OLD As String
Private mRENT_GROUP_NAME_OLD As String
Private mRENT_JOB_CODE_OLD As String
Private mRENT_JOB_NAME_OLD As String
Private mRENT_TYPE_CODE_OLD As String
Private mRENT_TYPE_NAME_OLD As String

Private Const CONST_SERVICE_OPTION = "1"

Private mColumnName(CONST_COL_COUNT) As String
Private mRow As Long

Private ModeEdit As Boolean

Private Enum COL_IMPORT_HEADER
   HEADER_BOOKMARK
   HEADER_DOC_NO
   HEADER_DOC_DATE
   HEADER_EFF_DATE
   HEADER_REMARK
   count
End Enum

Private Enum COL_IMPORT_DETAIL
   DETAIL_BOOKMARK
   EQ_TYPE_CODE
   RENT_GROUP_CODE
   RENT_TYPE_NAME
   RATE_IN_AMT
   RATE_OUT_AMT
   count
End Enum




Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClearField
   iMode = Add
   Call manageObjectHead(iMode)
   Call manageObjectDetail(Accept)
   Call manageButtonHead(iMode)
   Call manageButtonDetail(Initial)
   Call SetModeLocal(iMode)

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

   If iMode = Add Then
      Call ClearField
      Call ClearFieldDetailOnly
      iMode = Initial
       Call SetModeLocal(iMode)
       Call manageObjectHead(Initial)
       Call manageButtonHead(Initial)
       Call manageObjectDetail(Accept)
       Call manageButtonDetail(Accept)
   Else
      txtDocNo.Text = mOldDocNo
      Call ListData_GenRate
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

Private Sub cmdDetailAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   txtEqTypeCode.Text = ""
   txtEqTypeName.Text = ""
   txtRentGroupCode.Text = ""
   txtRentGroupName.Text = ""
   cboRentType.listindex = 0
   txtRateInAmt.Text = ""
   txtRateOutAmt.Text = ""
   cmdEqType.Enabled = True
   cmdRentGroup.Enabled = True
   
   Call manageObjectHead(Accept)
   Call manageObjectDetail(Add)
   Call manageButtonDetail(Add)
   mLock.UnlockUI
   txtEqTypeCode.SetFocus
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDetailAdd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDetailCancel_Click()
On Error GoTo ErrHandle
Dim lrow As Long
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   lrow = GridEX1.row
   GridEX1.row = lrow
   
   If GridEX1.ItemCount > 0 Then
      Call manageButtonDetail(Ready)
   Else
      Call manageButtonDetail(Initial)
      Call ClearFieldDetailOnly
   End If
   
   Call manageObjectHead(Add)
   Call manageObjectDetail(Accept)
   
   mLock.UnlockUI: Call GridEx1_RowColChange(GridEX1.row, 1): mLock.LockUI
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDetailCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDetailDel_Click()
On Error GoTo ErrHandle
Dim sRow As Long
Dim sDetail As String
If Not mLock.LockUI Then
      Exit Sub
   End If

   If GridEX1.ItemCount = 0 Then GoTo BEFORE_EXIT
   
   
   sRow = GridEX1.row
   
   If MsgBox(GetMsg(Delete_Data_Confirm, "รายละเอียดบัญชีอัตราพนักงานขับ/ควบคุม"), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      mLock.UnlockUI: If GridEX1.Enabled Then GridEX1.SetFocus
      GoTo BEFORE_EXIT
   End If


   mArray.Remove GridEX1.RowIndex(GridEX1.row)
   mGridEX.Rebind
   GridEX1.row = sRow
   If GridEX1.ItemCount < 1 Then
      txtEqTypeCode.Text = ""
      txtEqTypeName.Text = ""
      txtRentGroupCode.Text = ""
      txtRentGroupName.Text = ""
      cboRentType.listindex = 0
      txtRateInAmt.Text = ""
      txtRateOutAmt.Text = ""
      cmdEqType.Enabled = True
      cmdRentGroup.Enabled = True
      Call manageObjectDetail(Accept)
      Call manageButtonDetail(Initial)
   Else
      Call GridEx1_RowColChange(GridEX1.row, 1)
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDetailDel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDetailEdit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim row As Long
   If Not Validate_Detail Then GoTo BEFORE_EXIT
   If Not CheckDuplicateInGrid(True) Then
      GoTo BEFORE_EXIT
   End If
   Call Grid_Edit
   
   row = GridEX1.row
   
   Call manageObjectDetail(Ready)
   Call manageButtonDetail(Ready)
   Call manageObjectHead(Add)
   
   GridEX1.row = row
   
BEFORE_EXIT:
   ModeEdit = False
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   ModeEdit = False
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDetailEdit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDetailSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim row As Long
   
   row = mArray.ItemCount
   
   If Not Validate_Detail Then GoTo BEFORE_EXIT
   If Not CheckDuplicateInGrid Then
      GoTo BEFORE_EXIT
   End If
   Call Grid_Add
   row = row + 1
   GridEX1.row = row
   Call ClearFieldDetailOnly
   
   cboRentType.listindex = 0
   
'   Call manageObjectDetail(Accept)
'   Call manageButtonDetail(Ready)
'   Call manageObjectHead(Add)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDetailSave_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function Validate_Detail() As Boolean
On Error GoTo ErrHandle
Dim i As Long

   Validate_Detail = False
   
   If Not ValidateEqType Then GoTo BEFORE_EXIT    'รหัสเครื่องจักรกล
   If Not ValidateRentGroup Then GoTo BEFORE_EXIT   'กลุ่มเครื่องจักรกล
   
   If cboRentType.listindex = -1 And Trim$(cboRentType.Text) = "" Then      'ประเภทค่าเช่า
      Call GetResMsg(0, GetMsg(Missing_Data, lblRentType.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboRentType.Enabled Then cboRentType.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   For i = 0 To cboRentType.ListCount
      If cboRentType.List(i) = cboRentType.Text Then
         cboRentType.listindex = i
         Exit For
      End If
   Next i
   
   If Trim$(cboRentType.Text) <> (mRENT_TYPE_NAME_OLD) Then
      If cboRentType.listindex = -1 And Trim$(cboRentType.Text) <> "" Then      'ประเภทค่าเช่า
         Call GetResMsg(0, GetMsg(Invalid_Data, lblRentType.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If cboRentType.Enabled Then cboRentType.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Trim$(txtRateInAmt.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblRateInAmt.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtRateInAmt.Enabled Then txtRateInAmt.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not CheckNumberFloating(txtRateInAmt.Text, gConstFormat_9Digit) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblRateInAmt.Caption, " [ตัวเลขทศนิยม 7,2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtRateInAmt.Enabled Then txtRateInAmt.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtRateOutAmt.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblRateOutAmt.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtRateOutAmt.Enabled Then txtRateOutAmt.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not CheckNumberFloating(txtRateOutAmt.Text, gConstFormat_9Digit) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblRateOutAmt.Caption, " [ตัวเลขทศนิยม 7,2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtRateOutAmt.Enabled Then txtRateOutAmt.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   
   If Not ModeEdit Then
      If mArray.ItemCount > 0 Then
         For i = 1 To mArray.ItemCount
            If i <> GridEX1.row Then
               If mArray.data(i, CONST_EQ_TYPE_CODE_TMP) = Trim$(txtEqTypeCode.Text) And _
                  mArray.data(i, CONST_RENT_GROUP_CODE_TMP) = Trim$(txtRentGroupCode.Text) And _
                  mArray.data(i, CONST_RENT_TYPE_NAME) = Trim$(cboRentType.Text) Then
                  Call GetResMsg(0, "ข้อมูล รหัสเครื่องจักรกล, กลุ่มเครื่องจักรกล และประเภทค่าเช่า ไม่ถูกต้อง เนื่องจากได้มีการบันทึกไปแล้ว", , vbExclamation, MSG_TITLE_EXCLAMATION)
                  'If iMode = Add Then GridEX1.Row = i
                  mLock.UnlockUI: If GridEX1.Enabled Then GridEX1.SetFocus
                  GoTo BEFORE_EXIT
               End If
            End If
         Next
      End If
   End If

   Validate_Detail = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Detail")
   Err.Raise gErrhandler.LastErrNo, "Validate_Detail", gErrhandler.LastErrMsg
End Function


Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   iMode = edit
   Call SetModeLocal(iMode)
   Call GridEx1_RowColChange(GridEX1.row, 1)
   Call manageObjectHead(edit)
   Call manageObjectDetail(edit)
   Call manageButtonHead(edit)
   
   If GridEX1.ItemCount < 1 Then
      Call manageButtonDetail(Initial)
   Else
      Call manageButtonDetail(Ready)
   End If
   txtEqTypeCode.Enabled = True
   txtRentGroupCode.Enabled = True
   GridEX1.Enabled = True
   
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

Private Sub cmdEqType_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS129
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmEMSS129
   frm.gOPTION_STATUS = True
   Load frm
   If Not frm.LoadFormCancel Then
      frm.Show vbModal
      If Not frm.SelectCancel Then
         txtEqTypeCode.Text = frm.gId
         mEqTypeNameTmp = frm.gDesc
         txtEqTypeName.Text = mEqTypeNameTmp
         txtRentGroupCode.Text = ""
         txtRentGroupName.Text = ""
      End If
   End If
   mLock.UnlockUI: If txtEqTypeCode.Enabled Then txtEqTypeCode.SetFocus
   'Unload frm

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEqType_Click")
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
Private Sub cmdDocNo_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call MycmdSearch_Click
   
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

Private Sub cmdExportFile_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS232_3
Dim tsmFile As TextStream
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmEMSS232_3
   frm.filename = txtDocNo.Text
   frm.ImportOrExportFlag = False
   
   Load frm
   frm.Show vbModal
   
   If frm.isConFirm Then
      Dim pFileName As String
      pFileName = Trim$(frm.filename)
      If ExportFile.ExportFile(pFileName, mColumnName, mArrayForEmportFile) Then GoTo BEFORE_EXIT
      Call MsgBox("นำลงไฟล์ File เสร็จสิ้น", vbOKOnly, "แจ้งเตือน")
   End If

   Unload frm

   mLock.UnlockUI: If txtDocNo.Enabled Then txtDocNo.SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdExportFile_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub cmdImportFile_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS232_3
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmEMSS232_3
   
   frm.ImportOrExportFlag = True
   
   Load frm
   frm.Show vbModal
   
   If frm.isConFirm Then
      Dim pFileName As String
      pFileName = Trim$(frm.filename)
      If pFileName = "" Then GoTo BEFORE_EXIT
      If Not ImportFile(pFileName) Then GoTo BEFORE_EXIT
      'If ExportFile.ExportFile(pFileName, mColumnName, mArrayForEmportFile) Then GoTo BEFORE_EXIT
      Call MsgBox("นำเข้าไฟล์ เสร็จสิ้น", vbOKOnly, "แจ้งเตือน")
      txtDocNo.Text = mDocNo
      If LoadDataFromDocNo Then
         Call ListData_GenRate
      End If
   End If

   Unload frm

   mLock.UnlockUI: If txtDocNo.Enabled Then txtDocNo.SetFocus
 
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdImportFile_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ImportFile(path As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim arrData As Collection
Dim pData() As String
Dim tmpData As String
Dim i As Long
Dim j As Long
Dim tmp As String
Dim sMonth As String
Dim sYear As String
Dim isHeader As Boolean
Dim isDetail As Boolean
ImportFile = False

   Dim cls As clsImportFile
   Set cls = New clsImportFile
   Dim FileData As TextStream
   Dim count As Long
   If Not cls.OpenFile(path, FileData, COL_IMPORT_DETAIL.count) Then GoTo BEFORE_EXIT
   If Not cls.readFile(FileData) Then GoTo BEFORE_EXIT

   Set arrData = cls.data
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   isDetail = False
   isHeader = False
   
   
'   If Not ValidateFileHeader(pData, 1) Then GoTo BEFORE_EXIT
'
'   If Not SASDAddVar(gSASc, pSASD, "DOC_NO", pData(COL_IMPORT_HEADER.HEADER_DOC_NO)) Then GoTo BEFORE_EXIT
'   If Not SASDAddVar(gSASc, pSASD, "DOC_DATE", pData(COL_IMPORT_HEADER.HEADER_DOC_DATE)) Then GoTo BEFORE_EXIT
'   If Not SASDAddVar(gSASc, pSASD, "EFF_DATE", pData(COL_IMPORT_HEADER.HEADER_EFF_DATE)) Then GoTo BEFORE_EXIT
'   If Not SASDAddVar(gSASc, pSASD, "REMARK", pData(COL_IMPORT_HEADER.HEADER_REMARK)) Then GoTo BEFORE_EXIT
'
   count = 0
   For i = 1 To arrData.count

      ReDim pData(COL_IMPORT_DETAIL.count) As String
      
      pData = arrData(i)
      tmp = ""
      For j = 0 To COL_IMPORT_DETAIL.count
         tmp = tmp & pData(j)
         If pData(j) <> "" Then Exit For
      Next j
      If tmp = "" Then GoTo NEXT_LOOP

      If Not isHeader And Not isDetail And pData(COL_IMPORT_HEADER.HEADER_BOOKMARK) = FILE_BOOKMARK_DATA_HEADER Then
         isHeader = True
         If Not ValidateFileHeader(pData, i) Then GoTo BEFORE_EXIT
         'mFileBudgetEquipType = pData(COL_IMPORT_HEADER.FILE_BUDGET_EQUIP_TYPE)
         'mImpOption = pData(COL_IMPORT_HEADER.IMPORT_OPTION)

         If Not SASDAddVar(gSASc, pSASD, "DOC_NO", pData(COL_IMPORT_HEADER.HEADER_DOC_NO)) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSASc, pSASD, "DOC_DATE", DateDMY2YMD(pData(COL_IMPORT_HEADER.HEADER_DOC_DATE))) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSASc, pSASD, "EFF_DATE", DateDMY2YMD(pData(COL_IMPORT_HEADER.HEADER_EFF_DATE))) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSASc, pSASD, "REMARK", pData(COL_IMPORT_HEADER.HEADER_REMARK)) Then GoTo BEFORE_EXIT

         GoTo NEXT_LOOP
      End If
      
      If isHeader And Not isDetail And pData(COL_IMPORT_DETAIL.DETAIL_BOOKMARK) = FILE_BOOKMARK_DEATIL Then
         isDetail = True
         GoTo NEXT_LOOP
      End If
      
      If Not ValidateFileDetail(pData, i) Then GoTo BEFORE_EXIT
      
      If Not SASDAddVar_Array(gSASc, pSASD, "EQ_TYPE_CODE", pData(COL_IMPORT_DETAIL.EQ_TYPE_CODE), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "RENT_GROUP_CODE", pData(COL_IMPORT_DETAIL.RENT_GROUP_CODE), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "RENT_TYPE_NAME", pData(COL_IMPORT_DETAIL.RENT_TYPE_NAME), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "RATE_IN_AMT", pData(COL_IMPORT_DETAIL.RATE_IN_AMT), count) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "RATE_OUT_AMT", pData(COL_IMPORT_DETAIL.RATE_OUT_AMT), count) Then GoTo BEFORE_EXIT

count = count + 1
NEXT_LOOP:
   Next i
   
   If Not SASDAddVar(gSASc, pSASD, "ROW_COUNT", count) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_CENTER", gUser.Org_Center) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_NAME", gUser.ORG_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT
   If Not CallService(gSASc, "E2_ImpRateDrive", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Insert(gSASc, rcode) Then GoTo BEFORE_EXIT
   
   mDocNo = gSASc.SASDGetValue(rcode, "DOC_NO")
   
   
   'MskDoh_id.Text = Format_DohId(gSASc.SASDGetValue(rcode, "DOH_NO"))
   
   'Call MyMskDoh_idEnter
   
ImportFile = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ImportFile")
   Err.Raise gErrhandler.LastErrNo, "ImportFile", gErrhandler.LastErrMsg
End Function

Private Function ValidateFileDetail(pData() As String, row As Long) As Boolean
On Error GoTo ErrHandle
ValidateFileDetail = False
   
   Dim strMsg As String
   Dim dohLen As Long
   Dim pTmpRateInAmt As String
   Dim pTmpRateOutAmt As String
   
   Dim pTmpPositionPoint As Long
   
   Dim pTmp1 As String
   Dim pTmp2 As String
   
   strMsg = " บรรทัดที่ " & row + 1 & " "
   
'   If mFileBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
'      dohLen = 14
'   Else ' นอกเงินทุน
'      dohLen = 13
'   End If

' ***** Check EQ_TYPE_CODE *****
   If pData(COL_IMPORT_DETAIL.EQ_TYPE_CODE) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblEqType.Caption & " " & strMsg), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If Len(pData(COL_IMPORT_DETAIL.EQ_TYPE_CODE)) > 2 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblEqType.Caption & " " & strMsg, "ไม่เกิน 2 ตัวอักษร"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If

' ***** Check RENT_GROUP_CODE *****
   If pData(COL_IMPORT_DETAIL.RENT_GROUP_CODE) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblRentGroup.Caption & " " & strMsg), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If Len(pData(COL_IMPORT_DETAIL.RENT_GROUP_CODE)) > 2 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblRentGroup.Caption & " " & strMsg, "ไม่เกิน 2 ตัวอักษร"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
' ***** Check RENT_TYPE_NAME *****
   If pData(COL_IMPORT_DETAIL.RENT_TYPE_NAME) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblRentType.Caption & " " & strMsg), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If Len(pData(COL_IMPORT_DETAIL.RENT_TYPE_NAME)) > 50 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblRentType.Caption & " " & strMsg, "ไม่เกิน 50 ตัวอักษร"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   
' ***** Check RATE_IN_AMT *****
   pTmpRateInAmt = pData(COL_IMPORT_DETAIL.RATE_IN_AMT)
   If pTmpRateInAmt = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblRateInAmt.Caption & " " & strMsg), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   pTmpRateInAmt = Format_Number(pTmpRateInAmt, 2)

   pTmpPositionPoint = InStr(pTmpRateInAmt, ".")
   If pTmpPositionPoint > 0 Then
      pTmp1 = ""
      pTmp2 = ""
      pTmp1 = Mid$(pTmpRateInAmt, 1, pTmpPositionPoint - 1)
      pTmp2 = Mid$(pTmpRateInAmt, pTmpPositionPoint + 1, Len(pTmpRateInAmt) - pTmpPositionPoint)
      
      If Not IsNumeric(pTmp1) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblRateInAmt.Caption & " (หน้าจุดทศนิยม)" & strMsg, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
      If Not IsNumeric(pTmp2) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblRateInAmt.Caption & " (หลังจุดทศนิยม)" & strMsg, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
      
      If Len(pTmp1) > 7 Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblRateInAmt.Caption & " " & strMsg, "ตัวเลขหน้าจุดทศนิยมต้องไม่เกิน 7 หลัก"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
      If Len(pTmp2) > 2 Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblRateInAmt.Caption & " " & strMsg, "ตัวเลขหลังจุดทศนิยมต้องไม่เกิน 2 หลัก"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
   Else
      If Not IsNumeric(pTmpRateInAmt) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblRateInAmt.Caption & " " & strMsg, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
      If Len(pTmpRateInAmt) > 7 Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblRateInAmt.Caption & " " & strMsg, "ไม่เกิน 7 หลัก"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
   End If

' ***** Check RATE_OUT_AMT *****
   pTmpRateOutAmt = pData(COL_IMPORT_DETAIL.RATE_OUT_AMT)
   If pTmpRateOutAmt = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblRateOutAmt.Caption & " " & strMsg), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If

   pTmpPositionPoint = InStr(pTmpRateOutAmt, ".")
   If pTmpPositionPoint > 0 Then
      pTmp1 = ""
      pTmp2 = ""
      pTmp1 = Mid$(pTmpRateInAmt, 1, pTmpPositionPoint - 1)
      pTmp2 = Mid$(pTmpRateInAmt, pTmpPositionPoint + 1, Len(pTmpRateOutAmt) - pTmpPositionPoint)
      
      If Not IsNumeric(pTmp1) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblRateOutAmt.Caption & " (หน้าจุดทศนิยม)" & strMsg, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
      If Not IsNumeric(pTmp2) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblRateOutAmt.Caption & " (หลังจุดทศนิยม)" & strMsg, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
      
      If Len(pTmp1) > 7 Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblRateOutAmt.Caption & " " & strMsg, "ตัวเลขหน้าจุดทศนิยมต้องไม่เกิน 7 หลัก"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
      If Len(pTmp2) > 2 Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblRateOutAmt.Caption & " " & strMsg, "ตัวเลขหลังจุดทศนิยมต้องไม่เกิน 2 หลัก"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
   Else
      If Not IsNumeric(pTmpRateOutAmt) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblRateOutAmt.Caption & " " & strMsg, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
      If Len(pTmpRateOutAmt) > 7 Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblRateOutAmt.Caption & " " & strMsg, "ไม่เกิน 7 หลัก"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
   End If
   
   ValidateFileDetail = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateFileDetail")
   Err.Raise gErrhandler.LastErrNo, "ValidateFileDetail", gErrhandler.LastErrMsg
End Function
Private Function ValidateFileHeader(pData() As String, row As Long) As Boolean
On Error GoTo ErrHandle

   ValidateFileHeader = False
   
   Dim strMsg As String
   Dim pTmpDocDate As String
   Dim pTmpEffDate As String
   
   Dim pTmpDD As String
   Dim pTmpMM As String
   Dim pTmpYYYY As String
   
   Dim pTmpPositionSlash1 As Long
   Dim pTmpPositionSlash2 As Long
   
   strMsg = " บรรทัดที่ " & row + 1 & " "

' ***** Check Header DOC_NO *****
   If pData(COL_IMPORT_HEADER.HEADER_DOC_NO) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblDocNo.Caption & " " & strMsg), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If Len(pData(COL_IMPORT_HEADER.HEADER_DOC_NO)) > 40 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblDocNo.Caption & " " & strMsg & "ไม่เกิน 40 ตัวอักษร"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
      
      
' ***** Check Header DOC_DATE *****
   pTmpDocDate = pData(COL_IMPORT_HEADER.HEADER_DOC_DATE)
   If pTmpDocDate = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblDocDate(1).Caption & " " & strMsg, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If Len(pTmpDocDate) <> 10 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblDocDate(1).Caption & " " & strMsg, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   pTmpPositionSlash1 = InStr(pTmpDocDate, "/")
   If pTmpPositionSlash1 > 0 Then
      pTmpDD = Mid$(pTmpDocDate, 1, 2)
      pTmpMM = Mid$(pTmpDocDate, 4, 2)
      pTmpYYYY = Mid$(pTmpDocDate, 7, 4)
      
      If Not IsNumeric(pTmpDD) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblDocDate(1).Caption & " " & strMsg, " (ข้อมูลวันต้องเป็นรูปแบบตัวเลข) โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
      If Not IsNumeric(pTmpMM) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblDocDate(1).Caption & " " & strMsg, " (ข้อมูลเดือนต้องเป็นรูปแบบตัวเลข) โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
      If Not IsNumeric(pTmpYYYY) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblDocDate(1).Caption & " " & strMsg, " (ข้อมูลปีต้องเป็นรูปแบบตัวเลข) โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
      
      
      
      If Not Validate_Date(pTmpDocDate, True, , lblDocDate(1).Caption, True, False) Then
         GoTo BEFORE_EXIT
      End If
            
   Else
      Call GetResMsg(0, GetMsg(Invalid_Data, lblDocDate(1).Caption & " " & strMsg, "ข้อมูลต้องมีรูปแบบ DD/MM/YYYY โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
     
' ***** Check Header EFF_DATE *****
   If pData(COL_IMPORT_HEADER.HEADER_EFF_DATE) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblEffDate(2).Caption & " " & strMsg, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   pTmpEffDate = pData(COL_IMPORT_HEADER.HEADER_EFF_DATE)
   If pTmpEffDate = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblEffDate(2).Caption & " " & strMsg, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   If Len(pTmpEffDate) <> 10 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblEffDate(2).Caption & " " & strMsg, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   pTmpPositionSlash1 = 0
   pTmpPositionSlash1 = InStr(pTmpEffDate, "/")
   If pTmpPositionSlash1 > 0 Then
      pTmpDD = Mid$(pTmpEffDate, 1, 2)
      pTmpMM = Mid$(pTmpEffDate, 4, 2)
      pTmpYYYY = Mid$(pTmpEffDate, 7, 4)
      
      If Not IsNumeric(pTmpDD) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblEffDate(2).Caption & " " & strMsg, " (ข้อมูลวันต้องเป็นรูปแบบตัวเลข) โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
      If Not IsNumeric(pTmpMM) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblEffDate(2).Caption & " " & strMsg, " (ข้อมูลเดือนต้องเป็นรูปแบบตัวเลข) โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
      If Not IsNumeric(pTmpYYYY) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblEffDate(2).Caption & " " & strMsg, " (ข้อมูลปีต้องเป็นรูปแบบตัวเลข) โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
      If Not Validate_Date(pTmpEffDate, True, , lblEffDate(2).Caption, True, False) Then
         GoTo BEFORE_EXIT
      End If
   Else
      Call GetResMsg(0, GetMsg(Invalid_Data, lblEffDate(2).Caption & " " & strMsg, "ข้อมูลต้องมีรูปแบบ DD/MM/YYYY โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   
' ***** Check Header REMARK *****
   If pData(COL_IMPORT_HEADER.HEADER_REMARK) <> "" Then
'      Call GetResMsg(0, GetMsg(Missing_Data, lblRemark.Caption & " " & strMsg, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      GoTo BEFORE_EXIT
      If Len(pData(COL_IMPORT_HEADER.HEADER_REMARK)) > 250 Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblRemark.Caption & " " & strMsg & "ไม่เกิน 250 ตัวอักษร"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If

   End If

   
   
   
'   If pData(COL_IMPORT_HEADER.EQ_CON_NO) = "" Then
'      Call GetResMsg(0, GetMsg(Missing_Data, "เลขที่สัญญา " & strMsg), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      GoTo BEFORE_EXIT
'   End If
'   If Len(pData(COL_IMPORT_HEADER.EQ_CON_NO)) > 40 Then
'      Call GetResMsg(0, GetMsg(Missing_Data, "เลขที่สัญญา " & strMsg), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      GoTo BEFORE_EXIT
'   End If
'   If pData(COL_IMPORT_HEADER.RECEIPT_ORDER) = "" Then
'      Call GetResMsg(0, GetMsg(Missing_Data, "ครั้งที่ตรวจรับ " & strMsg), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      GoTo BEFORE_EXIT
'   End If
'
'   If Not IsNumeric(pData(COL_IMPORT_HEADER.RECEIPT_ORDER)) Then
'      Call GetResMsg(0, GetMsg(Invalid_Data, "ครั้งที่ตรวจรับ " & strMsg, "[ตัวเลข]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      GoTo BEFORE_EXIT
'   End If
'
'   If Format_Number(pData(COL_IMPORT_HEADER.RECEIPT_ORDER), 0, False) > 99 Then
'      Call GetResMsg(0, GetMsg(Invalid_Data, "ครั้งที่ตรวจรับ " & strMsg, "ไม่เกิน 99"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      GoTo BEFORE_EXIT
'   End If
'
'
'   If pData(COL_IMPORT_HEADER.EQ_TYPE_CODE) = "" Then
'      Call GetResMsg(0, GetMsg(Missing_Data, "รหัสเครื่องจักรกล " & strMsg), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      GoTo BEFORE_EXIT
'   End If
'
'   If Not IsNumeric(pData(COL_IMPORT_HEADER.EQ_TYPE_CODE)) Then
'      Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสเครื่องจักรกล " & strMsg, "[ตัวเลข]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      GoTo BEFORE_EXIT
'   End If
'
'   If Format_Number(pData(COL_IMPORT_HEADER.EQ_TYPE_CODE), 0, False) > 99 Then
'      Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสเครื่องจักรกล " & strMsg, "ไม่เกิน 99"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      GoTo BEFORE_EXIT
'   End If
'
'
'
'   If pData(COL_IMPORT_HEADER.IMPORT_OPTION) = "" Then
'      Call GetResMsg(0, GetMsg(Missing_Data, "มีรหัสกรมแล้ว " & strMsg), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      GoTo BEFORE_EXIT
'   End If
'
'   If pData(COL_IMPORT_HEADER.IMPORT_OPTION) <> "Y" And pData(COL_IMPORT_HEADER.IMPORT_OPTION) <> "N" Then
'
'      Call GetResMsg(0, GetMsg(Invalid_Data, "มีรหัสกรมแล้ว " & strMsg, "Y = มีหมายเลขรหัสกรมแล้ว  N = กำหนดหมายเลขรหัสกรมใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      GoTo BEFORE_EXIT
'   End If
   
   
   
   ValidateFileHeader = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateFileHeader")
   Err.Raise gErrhandler.LastErrNo, "ValidateFileHeader", gErrhandler.LastErrMsg
End Function



Private Sub cmdRentGroup_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS228
Dim sData As String

   If Not mLock.LockUI Then
      Exit Sub
   End If
   If Not ValidateEqType Then GoTo BEFORE_EXIT
   Set frm = New frmEMSS228
   frm.gOPTION_STATUS = True
   frm.EQ_TYPE_CODE = Trim$(txtEqTypeCode.Text)
   Load frm
   If Not frm.LoadFormCancel Then
      frm.Show vbModal
      If Not frm.SelectCancel Then
         txtRentGroupCode.Text = frm.RENT_GROUP_CODE
         mRentGroupNameTmp = frm.RENT_GROUP_NAME
         txtRentGroupName.Text = mRentGroupNameTmp
      End If
   End If
   mLock.UnlockUI: If txtRentGroupCode.Enabled Then txtRentGroupCode.SetFocus
   Unload frm
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdRentGroup_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub cmdLastRate_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim lrow As Long
   mArray.Clear
   mGridEX.Rebind
   If Not GetLastRate Then GoTo BEFORE_EXIT
   lrow = GridEX1.row
   GridEX1.row = lrow
   mLock.UnlockUI: Call GridEx1_RowColChange(GridEX1.row, 1): mLock.LockUI
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdLastRate_Click")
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
   Dim errCode As Long

   Load frmPreview

   Set mClsReport = New clsRptEMSS262

   Set mClsReport.VSPrinter = frmPreview.mSVSP
   Set mClsReport.CGridArray = mArray

   If Not mClsReport.Previews(mErrCode) Then GoTo BEFORE_EXIT
   Call Openform_Child(frmPreview, frmMain.hwnd, True)

BEFORE_EXIT:
   Call mArray.init(CONST_COL_COUNT)
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not mClsReport Is Nothing Then Set mClsReport = Nothing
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

   If Not Validate_Data Then GoTo BEFORE_EXIT
   
   If iMode = Add Then
      If Not InsertData Then GoTo BEFORE_EXIT
   Else
      If Not UpdateData Then GoTo BEFORE_EXIT
   End If
   
   Call ListData_GenRate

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
   Call MycmdSearch_Click
   
   If GridEX1.ItemCount > 0 Then
      Call manageButtonHead(Ready)
   Else
      Call manageButtonHead(Initial)
   End If
   
   Call manageObjectHead(Ready)
   Call manageObjectDetail(Accept)
   Call manageButtonDetail(Accept)
   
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
Private Function MycmdSearch_Click() As Boolean
On Error GoTo ErrHandle
Dim frm As frmEMSS262_1

   Set frm = New frmEMSS262_1
   Load frm
   frm.Show vbModal
   If Not frm.SelectCancel Then
      mRateDrvID = frm.gRATE_DRV_ID
      txtDocNo.Text = frm.gDOC_NO
      Call ListData_GenRate
      
      If Validate_Date(mskDate(1).Text, True, , lblEffDate(2).Caption, False, True) Then
         cmdEdit.Enabled = False
         cmdDelete.Enabled = False
      End If
      
   End If
   Unload frm
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyCmdDoc_noClick")
   Err.Raise gErrhandler.LastErrNo, "MyCmdDoc_noClick", gErrhandler.LastErrMsg
End Function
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
Dim i As Long
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set mGridEX = New CGridEX
   Set mArray = New CgrdArray
   Set mArrayForEmportFile = New CgrdArray
   
   mSCREEN_NO = SCREEN_ID
   Me.tag = mSCREEN_NO
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdDocNo.tag = "SEARCH"
   cmdPrint.tag = "PRINT"
   cmdImportFile.tag = "IMPORT"
   cmdExportFile.tag = "EXPORT"
   Call InitForm_Style(Me, True, True, True)
   Call InitGrid
   Call ClearField
   iMode = Initial
   Call SetModeLocal(iMode)
   
   Call manageObjectHead(Initial)
   Call manageObjectDetail(Accept)
   Call manageButtonHead(Initial)
   Call manageButtonDetail(Accept)
   
   For i = cmdDate.LBound To cmdDate.UBound
      cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
   Next i
   
   mlRowCount = 4
   ReDim mVarData(1 To 4, 1 To mlRowCount)

   Call SetCombo
   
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
Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
            
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
          obj.Text = ""
      End If
      If TypeOf obj Is ComboBox Then
         obj.Text = ""
         obj.listindex = -1
      End If
      If TypeOf obj Is MaskEdBox Then
         If obj.Name = mskDate(0).Name Or obj.Name = mskDate(1).Name Then
            obj.Text = "__/__/____"
         End If
      End If
   Next
   mRateDrvID = "": mSYS_DATE = ""
   mDOH_NO = ""
   mArray.Clear
   mGridEX.Rebind
   mEQ_TYPE_CODE_OLD = "": mEQ_TYPE_NAME_OLD = ""
   mRENT_GROUP_CODE_OLD = "": mRENT_GROUP_NAME_OLD = ""
   mRENT_JOB_CODE_OLD = ""
   mRENT_JOB_NAME_OLD = ""
   mRENT_TYPE_CODE_OLD = ""
   mRENT_TYPE_NAME_OLD = ""
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub
Private Sub ClearField_NonClear_Docno()
On Error GoTo ErrHandle
Dim obj As control
            
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         If obj.Name <> txtDocNo.Name Then
            obj.Text = ""
         End If
      End If
      If TypeOf obj Is ComboBox Then
         obj.Text = ""
         obj.listindex = -1
      End If
      If TypeOf obj Is MaskEdBox Then
         If obj.Name = mskDate(0).Name Or obj.Name = mskDate(1).Name Then
            obj.Text = "__/__/____"
         End If
      End If
   Next
   'mRateDrvID = ""
   mSYS_DATE = ""
   mDOH_NO = ""
   mArray.Clear: mGridEX.Rebind
   mEQ_TYPE_CODE_OLD = "": mEQ_TYPE_NAME_OLD = ""
   mRENT_GROUP_CODE_OLD = "": mRENT_GROUP_NAME_OLD = ""
   mRENT_JOB_CODE_OLD = ""
   mRENT_JOB_NAME_OLD = ""
   mRENT_TYPE_CODE_OLD = ""
   mRENT_TYPE_NAME_OLD = ""
   
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField_NonClear_Docno")
   Err.Raise gErrhandler.LastErrNo, "ClearField_NonClear_Docno", gErrhandler.LastErrMsg
End Sub
Private Sub ClearFieldDetailOnly()
On Error GoTo ErrHandle
'Dim obj As control
'   For Each obj In Me
'      If TypeOf obj Is SmartTextBox Then
'          obj.Text = ""
'      End If
''      If TypeOf obj Is ComboBox Then
''         obj.Text = ""
''         obj.listindex = -1
''      End If
'      If TypeOf obj Is MaskEdBox Then
'         If obj.Name = mskDate(0).Name Or obj.Name = mskDate(1).Name Then
'            obj.Text = "__/__/____"
'         End If
'      End If
'   Next
   
   txtEqTypeCode.Text = "": txtEqTypeName.Text = ""
   txtRentGroupCode.Text = "": txtRentGroupName.Text = ""
   cboRentType.listindex = -1
   txtRateInAmt.Text = "": txtRateOutAmt.Text = ""
   
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearFieldDetailOnly")
   Err.Raise gErrhandler.LastErrNo, "ClearFieldDetailOnly", gErrhandler.LastErrMsg
End Sub

Private Sub SetCombo()
On Error GoTo ErrHandle
   
   If Not LoadDataCbo_RentType(cboRentType, mRentType(), True) Then GoTo BEFORE_EXIT

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetCombo")
   Err.Raise gErrhandler.LastErrNo, "SetCombo", gErrhandler.LastErrMsg
End Sub


Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set mLock = Nothing
   Set mGridEX = Nothing
   Set mArray = Nothing
   Set frmEMSS262 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Dim i As Long
Dim pTmpDesc As String

   Call Grid_Init_Default(GridEX1, False, True, True)


   i = 0



   pTmpDesc = "รหัส-กลุ่มเครื่องจักรกล"
   'mColumnName(i) = pTmpDesc
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, pTmpDesc, 20, jgexAlignCenter)
   'i = i + 1

   pTmpDesc = CONST_COL_NAME_3
   'mColumnName(i) = pTmpDesc
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, pTmpDesc, 28, jgexAlignLeft)
   'i = i + 1

   pTmpDesc = CONST_COL_NAME_4
   'mColumnName(i) = pTmpDesc
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, pTmpDesc, 16, jgexAlignLeft)
   'i = i + 1

   pTmpDesc = CONST_COL_NAME_5
   'mColumnName(i) = pTmpDesc
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, pTmpDesc, 17, jgexAlignRight)
   'i = i + 1
   
   pTmpDesc = CONST_COL_NAME_6
   'mColumnName(i) = pTmpDesc
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, pTmpDesc, 17, jgexAlignRight)
   'i = i + 1

   m_TotalWidth = 100

   Call CrateGrid(GridEX1, m_GXColumns, m_TotalWidth)

   Call mArray.init(CONST_COL_COUNT)
   Call mArrayForEmportFile.init(CONST_COL_COUNT_FOR_EXPORT_FILE)

   Call mGridEX.InitObject(GridEX1, mArray, , False)

   mGridEX.AutoSortColumn = False
   mGridEX.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub
Private Sub GridEX1_Click()
On Error GoTo ErrHandle
   Call GridEx1_RowColChange(GridEX1.row, 1)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridEX1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function HilightGrid()
On Error GoTo ErrHandle

   If Not mArray Is Nothing Then
      If GridEX1.row < 0 Then GoTo BEFORE_EXIT
      If mArray.ItemCount > 0 Then
         mRow = GridEX1.row
         txtEqTypeCode.Text = mArray(mRow, CONST_EQ_TYPE_CODE_TMP)
         txtEqTypeName.Text = mArray(mRow, CONST_EQ_TYPE_NAME_TMP)
         mEQ_TYPE_CODE_OLD = txtEqTypeCode.Text
         mEQ_TYPE_NAME_OLD = txtEqTypeName.Text
         
         txtRentGroupCode.Text = mArray(mRow, CONST_RENT_GROUP_CODE_TMP)
         txtRentGroupName.Text = mArray(mRow, CONST_RENT_GROUP_NAME_TMP)
         mRENT_GROUP_CODE_OLD = txtRentGroupCode.Text
         mRENT_GROUP_NAME_OLD = txtRentGroupName.Text
        
         mRENT_TYPE_CODE_OLD = mArray(mRow, CONST_RENT_TYPE_CODE_TMP)
         cboRentType.Text = mArray(mRow, CONST_RENT_TYPE_NAME)
         mRENT_TYPE_NAME_OLD = cboRentType.Text
         
         txtRateInAmt.Text = mArray(mRow, CONST_RATE_IN_AMT)
         txtRateOutAmt.Text = mArray(mRow, CONST_RATE_OUT_AMT)
         
      End If
   End If


BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "HilightGrid")
   Err.Raise gErrhandler.LastErrNo, "HilightGrid", gErrhandler.LastErrMsg
End Function
Private Sub GridEx1_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle

   Call HilightGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridEx1_RowColChange")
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

   If iMode <> Ready Then GoTo BEFORE_EXIT
   Call ClearField_NonClear_Docno
   iMode = Initial

   Call SetModeLocal(iMode)
   
   Call manageObjectHead(Initial)
   Call manageObjectDetail(Accept)
   Call manageButtonHead(Initial)
   Call manageButtonDetail(Accept)
   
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

   If Trim$(txtDocNo.Text) = "" Then GoTo BEFORE_EXIT
   If iMode = Add Or iMode = edit Then GoTo BEFORE_EXIT
   If KeyCode = 13 Then
      If Not CheckKeyDown_Permission(cmdDocNo.tag, KeyCode) Then GoTo BEFORE_EXIT
      If LoadDataFromDocNo Then
         Call ListData_GenRate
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
Private Sub ListData_GenRate()
On Error GoTo ErrHandle
Dim obj As control

   If Not LoadData Then Call ClearField_NonClear_Docno: GoTo BEFORE_EXIT

   iMode = Ready
   
   Call manageObjectHead(Initial)
   Call manageButtonHead(Ready)
   Call manageObjectDetail(Accept)
   Call manageButtonDetail(Accept)
   Call SetModeLocal(iMode)
   cmdDelete.Visible = True
   cmdDelete.Enabled = True
   mLock.UnlockUI: Call GridEx1_RowColChange(GridEX1.row, 1): mLock.LockUI
   If Trim$(mskDate(1).Text) = "" And Trim$(mSYS_DATE) = "" Then GoTo BEFORE_EXIT
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ListData_GenRate")
   Err.Raise gErrhandler.LastErrNo, "ListData_GenRate", gErrhandler.LastErrMsg
End Sub
Private Function LoadData() As Boolean
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim sDOC_NO As String: Dim i As Long
Dim lngRowCount As Long: Dim lngColCount As String
Dim pDataReturn() As String: Dim sEND_DATE As String

Dim sTmp1 As String
Dim sTmp2 As String

sTmp1 = ""
sTmp2 = ""

LoadData = False
   mArrayForEmportFile.Clear
   mArray.Clear
   sDOC_NO = Trim$(txtDocNo.Text)
   If sDOC_NO = "" Then
        GoTo BEFORE_EXIT
   End If
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSASc, pSASD, "RATE_DRV_ID", mRateDrvID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", CONST_SERVICE_OPTION) Then GoTo BEFORE_EXIT
   
   ' *** Call Service ***
   If Not CallService(gSASc, "E2_GetRateDrive", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
    If Not SASDShow_Return_Get(gSASc, rcode, , , , lblEqType.Caption) Then GoTo BEFORE_EXIT

   'Output Data
   mRateDrvID = gSASc.SASDGetValue(rcode, "RATE_DRV_ID")
   mDocNo = gSASc.SASDGetValue(rcode, "DOC_NO")
   mOldDocNo = mDocNo
   mskDate(0).Text = UserDateToThai(gSASc.SASDGetValue(rcode, "DOC_DATE"))
   mskDate(1).Text = UserDateToThai(gSASc.SASDGetValue(rcode, "EFF_DATE"))
   txtRemark.Text = gSASc.SASDGetValue(rcode, "REMARK")
   txtCreateUser.Text = gSASc.SASDGetValue(rcode, "CREATE_USER")
   txtCreateDate.Text = UserDateToThai(gSASc.SASDGetValue(rcode, "CREATE_DATETIME"))
   txtUpdateUser.Text = gSASc.SASDGetValue(rcode, "UPDATE_USER")
   txtUpdateDate.Text = UserDateToThai(gSASc.SASDGetValue(rcode, "UPDATE_DATETIME"))
   mSYS_DATE = UserDateToThai(gSASc.SASDGetValue(rcode, "SYS_DATE"))
   
   lngRowCount = SASDGetValue(gSASc, rcode, ROW_COUNT)
   lngColCount = SASDGetValue(gSASc, rcode, COL_COUNT)
   ReDim pDataReturn(lngColCount - 1) As String
   ReDim pData(CONST_COL_COUNT - 1) As String
   For i = 0 To lngRowCount - 1
      Call GetData_Record_Array(gSASc, rcode, pDataReturn, i)
      
' **** For Export File ****
      If i = 0 Then
         mColumnName(0) = lblDocNo.Caption
         mColumnName(1) = mDocNo
         mColumnName(2) = lblDocDate(1).Caption
         mColumnName(3) = mskDate(0).Text
         mColumnName(4) = lblEffDate(2).Caption
         mColumnName(5) = mskDate(1).Text
         mColumnName(6) = lblRemark.Caption
         mColumnName(7) = txtRemark.Text
   
         pData(0) = " "
         pData(1) = " "
         pData(2) = " "
         pData(3) = " "
         pData(4) = " "
         pData(5) = " "
         mArrayForEmportFile.Add pData
   
         pData(0) = CONST_COL_NAME_1
         pData(1) = CONST_COL_NAME_2
         pData(2) = CONST_COL_NAME_3
         pData(3) = CONST_COL_NAME_4
         pData(4) = CONST_COL_NAME_5
         pData(5) = CONST_COL_NAME_6
         mArrayForEmportFile.Add pData
      End If
      
      If sTmp1 <> pDataReturn(1) Or sTmp2 <> pDataReturn(3) Then
         pData(CONST_EQ_TYPE_CODE_AND_RENT_GROUP_CODE) = pDataReturn(1) & "-" & pDataReturn(3)
         pData(CONST_RENT_GROUP_NAME) = pDataReturn(4)
         sTmp1 = pDataReturn(1)
         sTmp2 = pDataReturn(3)
     Else
         pData(CONST_EQ_TYPE_CODE_AND_RENT_GROUP_CODE) = ""
         pData(CONST_RENT_GROUP_NAME) = ""
      End If
      
      pData(CONST_RENT_TYPE_NAME) = pDataReturn(6)
      pData(CONST_RATE_IN_AMT) = FormatNumber(pDataReturn(7), 2, True)
      pData(CONST_RATE_OUT_AMT) = FormatNumber(pDataReturn(8), 2, True)
      pData(CONST_RATE_DRV_D_ID_TMP) = pDataReturn(0)
      pData(CONST_EQ_TYPE_CODE_TMP) = pDataReturn(1)
      pData(CONST_EQ_TYPE_NAME_TMP) = pDataReturn(2)
      pData(CONST_RENT_GROUP_CODE_TMP) = pDataReturn(3)
      pData(CONST_RENT_GROUP_NAME_TMP) = pDataReturn(4)
      pData(CONST_RENT_TYPE_CODE_TMP) = pDataReturn(5)
      pData(CONST_RATE_DRV_ID_TMP) = mRateDrvID
      
      mArray.Add pData
      
      pData(0) = pDataReturn(1)
      pData(1) = pDataReturn(3)
      pData(2) = pDataReturn(4)
      pData(CONST_RENT_TYPE_NAME + 1) = pDataReturn(6)
      pData(CONST_RATE_IN_AMT + 1) = FormatNumber(pDataReturn(7), 2, True)
      pData(CONST_RATE_OUT_AMT + 1) = FormatNumber(pDataReturn(8), 2, True)
      mArrayForEmportFile.Add pData
   Next i
   mGridEX.Rebind
   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function


Private Function LoadDataFromDocNo() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim sDOC_NO As String, sDoc_no_like As String
Dim sDOH_ID As String
Dim sDateFrom As String
Dim sDateTo As String
Dim sFormat As String
Dim pDataReturn() As String
Dim lngRowCount As Long, lngColCount As Long

Dim i As Long

   LoadDataFromDocNo = False

   mArray.Clear
   pSASD = gSASc.SASDAlloc

   'input Data
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_LEVEL", gUser.Org_Level) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_CENTER", gUser.Org_Center) Then GoTo BEFORE_EXIT

   sDOC_NO = ReplaceStarWithPercent(Trim$(txtDocNo.Text), sDoc_no_like)
   If Not SASDAddVar(gSASc, pSASD, "DOC_NO_LIKE", sDoc_no_like) Then GoTo BEFORE_EXIT
   If Trim$(txtDocNo.Text) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "DOC_NO", sDOC_NO) Then GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, pSASD, "ROW_COUNT_M", lngRowCount) Then
      GoTo BEFORE_EXIT
   End If

   ' *** Call Service ***
   If Not CallService(gSASc, "E2_LstRateDrive", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
    If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT

   'Output Data
   lngRowCount = SASDGetValue(gSASc, rcode, ROW_COUNT)
   lngColCount = SASDGetValue(gSASc, rcode, COL_COUNT)
   ReDim pDataReturn(lngColCount - 1) As String

   For i = 0 To lngRowCount - 1
      Call GetData_Record_Array(gSASc, rcode, pDataReturn, i)
      mRateDrvID = pDataReturn(4)
   Next i

   LoadDataFromDocNo = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataFromDocNo")
   Err.Raise gErrhandler.LastErrNo, "LoadDataFromDocNo", gErrhandler.LastErrMsg
End Function

Private Sub txtRemark_GotFocus()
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

Private Function CheckDuplicateInGrid(Optional isEditMode As Boolean = False) As Boolean
On Error GoTo ErrHandle
   Dim pData() As String
   Dim i As Long
   Dim pTmpEqTypeCode As String
   Dim pTmpRentGroupCode As String
   Dim pTmpRentTypeCode As String
   
   CheckDuplicateInGrid = False
   
   For i = 1 To mArray.ItemCount
      pTmpEqTypeCode = mArray(i, CONST_EQ_TYPE_CODE_TMP)
      pTmpRentGroupCode = mArray(i, CONST_RENT_GROUP_CODE_TMP)
      pTmpRentTypeCode = mArray(i, CONST_RENT_TYPE_CODE_TMP)
      If i = GridEX1.row And isEditMode Then GoTo NEXT_LOOP
      If pTmpEqTypeCode = Trim$(txtEqTypeCode.Text) And _
         pTmpRentGroupCode = Trim$(txtRentGroupCode.Text) And _
         pTmpRentTypeCode = mRentType(cboRentType.listindex, 0) Then
         'Call GetResMsg(0 , GetMsg(Invalid_Data, lblEqType.Caption & ", " & lblRentGroup & ", " & lblRentType & " ซ้ำ", " โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         Call GetResMsg(0, lblEqType.Caption & ", " & lblRentGroup & ", " & lblRentType & " ซ้ำ โปรดระบุใหม่")
         mLock.UnlockUI: If txtEqTypeCode.Enabled Then txtEqTypeCode.SetFocus
         GoTo BEFORE_EXIT
      End If
NEXT_LOOP:
   Next
   
   CheckDuplicateInGrid = True


BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckDuplicateInGrid")
   Err.Raise gErrhandler.LastErrNo, "CheckDuplicateInGrid", gErrhandler.LastErrMsg
End Function

Private Sub Grid_Add()
On Error GoTo ErrHandle
Dim pData() As String

   ReDim pData(CONST_COL_COUNT - 1) As String
   
   pData(CONST_EQ_TYPE_CODE_AND_RENT_GROUP_CODE) = txtEqTypeCode.Text & "-" & txtRentGroupCode.Text
   pData(CONST_RENT_GROUP_NAME) = mRentGroupNameTmp
   pData(CONST_RENT_TYPE_NAME) = mRentType(cboRentType.listindex, 1)
   pData(CONST_RATE_IN_AMT) = Format_Number(txtRateInAmt.Text)
   pData(CONST_RATE_OUT_AMT) = Format_Number(txtRateOutAmt.Text)
   
   pData(CONST_EQ_TYPE_CODE_TMP) = txtEqTypeCode.Text
   pData(CONST_RENT_GROUP_CODE_TMP) = txtRentGroupCode.Text
   pData(CONST_RENT_TYPE_CODE_TMP) = mRentType(cboRentType.listindex, 0)
   
   pData(CONST_EQ_TYPE_NAME_TMP) = txtEqTypeName.Text
   pData(CONST_RENT_GROUP_NAME_TMP) = txtRentGroupName.Text
   
   mArray.Add pData
   mGridEX.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Grid_Add")
   Err.Raise gErrhandler.LastErrNo, "Grid_Add", gErrhandler.LastErrMsg
End Sub

Private Sub Grid_Edit()
On Error GoTo ErrHandle
Dim pData() As String
Dim row As Long
   
   row = GridEX1.row
   mArray(row, CONST_EQ_TYPE_CODE_TMP) = txtEqTypeCode.Text
   If Trim$(txtEqTypeCode.Text) = Trim$(mEQ_TYPE_CODE_OLD) Then txtEqTypeName.Text = mEQ_TYPE_NAME_OLD
   mArray(row, CONST_EQ_TYPE_NAME_TMP) = txtEqTypeName.Text
   
   mArray(row, CONST_RENT_GROUP_CODE_TMP) = txtRentGroupCode.Text
   If Trim$(txtRentGroupCode.Text) = Trim$(mRENT_GROUP_CODE_OLD) Then txtRentGroupName.Text = mRENT_GROUP_NAME_OLD
   
   
   
   If mArray(row, CONST_EQ_TYPE_CODE_AND_RENT_GROUP_CODE) <> "" Then
      mArray(row, CONST_EQ_TYPE_CODE_AND_RENT_GROUP_CODE) = Trim$(txtEqTypeCode.Text) & "-" & Trim$(txtRentGroupCode.Text)
      mArray(row, CONST_RENT_GROUP_NAME) = txtRentGroupName.Text
   End If
   
   mArray(row, CONST_RATE_IN_AMT) = Format_Number(txtRateInAmt.Text)
   mArray(row, CONST_RATE_OUT_AMT) = Format_Number(txtRateOutAmt.Text)
   
   If Trim$(cboRentType.Text) = Trim$(mRENT_TYPE_NAME_OLD) Then
      mArray(row, CONST_RENT_TYPE_CODE_TMP) = mRENT_TYPE_CODE_OLD
      mArray(row, CONST_RENT_TYPE_NAME) = mRENT_TYPE_NAME_OLD
   Else
      mArray(row, CONST_RENT_TYPE_CODE_TMP) = mRentType(cboRentType.listindex, 0)
      mArray(row, CONST_RENT_TYPE_NAME) = mRentType(cboRentType.listindex, 1)
   End If

   mArray(row, CONST_RENT_TYPE_CODE_TMP) = mRentType(cboRentType.listindex, 0)
   'Change By Taweewat 30/06/2004
   'mGridEX.Rebind
   mGridEX.RefreshRowIndex (GridEX1.row)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Grid_Edit")
   Err.Raise gErrhandler.LastErrNo, "Grid_Edit", gErrhandler.LastErrMsg
End Sub

Private Function Validate_Data() As Boolean
On Error GoTo ErrHandle
Dim sFormat As String

   Validate_Data = False
   
   If Trim$(txtDocNo.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblDocNo.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtDocNo.Enabled Then txtDocNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If mskDate(0).Text = gConstMskDate Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblDocDate(1).Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If mskDate(0).Enabled Then mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   'If Not Validate_Date_MaskEd(mskDate(0), lblDocDate(1).Caption, True) Then
   If Not Validate_Date(mskDate(0), True, , lblDocDate(1).Caption, True, False) Then
      mLock.UnlockUI: If mskDate(0).Enabled Then mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If mskDate(1).Text = gConstMskDate Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblEffDate(2).Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If mskDate(1).Enabled Then mskDate(1).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   'If Not Validate_Date_MaskEd(mskDate(1), lblEffDate(2).Caption, True) Then
   If Not Validate_Date(mskDate(1), True, , lblEffDate(2).Caption, True, False) Then
      mLock.UnlockUI: If mskDate(1).Enabled Then mskDate(1).SetFocus
      GoTo BEFORE_EXIT
   End If

   If mArray.ItemCount = 0 Then
      Call GetResMsg(0, GetMsg(Require_Data_InGrid, "รายละเอียด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If cmdDetailAdd.Enabled Then cmdDetailAdd.SetFocus
      GoTo BEFORE_EXIT
   End If

   Validate_Data = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Data")
   Err.Raise gErrhandler.LastErrNo, "Validate_Data", gErrhandler.LastErrMsg
End Function

Private Function InsertData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String

InsertData = False

   pSASD = gSASc.SASDAlloc

   'Input Data
   If Not Input_InsVarData(pSASD) Then GoTo BEFORE_EXIT

   ' *** Call Service ***
   If Not CallService(gSASc, "E2_InsRateDrive", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT

   mRateDrvID = SASDGetValue(gSASc, rcode, "RET_RATE_DRV_ID")

   'Check data
   If Not SASDShow_Return_Insert(gSASc, rcode) Then GoTo BEFORE_EXIT
   
   'Call Message Show Add Data Complete
   Call GetResMsg(0, GetMsg(Add_Data_Ready), , vbInformation, MSG_TITLE_INFORMATION)

   InsertData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "InsertData")
   Err.Raise gErrhandler.LastErrNo, "InsertData", gErrhandler.LastErrMsg
End Function



Private Function UpdateData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String

UpdateData = False

   pSASD = gSASc.SASDAlloc

   'Input Data
   If Not Input_InsVarData(pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASD, "RATE_DRV_ID", mRateDrvID) Then GoTo BEFORE_EXIT

   ' *** Call Service ***
   If Not CallService(gSASc, "E2_UpdRateDrive", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Update(gSASc, rcode) Then GoTo BEFORE_EXIT
   
   'Call Message Show Add Data Complete
   Call GetResMsg(0, GetMsg(Edit_Data_Ready), , vbInformation, MSG_TITLE_INFORMATION)

UpdateData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateData")
   Err.Raise gErrhandler.LastErrNo, "UpdateData", gErrhandler.LastErrMsg
End Function

Private Function Input_InsVarData(ByVal pSASD As Long) As Boolean
On Error GoTo ErrHandle
Dim k As Long
Dim i As Long
Dim sRENT_TYPE_CODE As String
Dim sRATE_IN_AMT  As String
Dim sRATE_OUT_AMT As String
Dim sSERVICE_OPTION  As String
Dim sRATE_DRV_ID As String
Dim sDOC_NO   As String
Dim sDOH_ID   As String
Dim sDoh_no   As String
Dim sDOC_DATE As String
Dim sEFF_DATE   As String
Dim sEND_DATE As String
Dim sREMARK  As String
Dim sROWS As Long

Dim sEQ_TYPE_CODE As String
Dim sRENT_GROUP_CODE As String

Input_InsVarData = False

   sROWS = 0
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   For i = 1 To mArray.ItemCount
      sEQ_TYPE_CODE = mArray.data(i, CONST_EQ_TYPE_CODE_TMP)
      sRENT_GROUP_CODE = mArray.data(i, CONST_RENT_GROUP_CODE_TMP)
      sRENT_TYPE_CODE = mArray.data(i, CONST_RENT_TYPE_CODE_TMP)
      sRATE_IN_AMT = Format_Number(mArray.data(i, CONST_RATE_IN_AMT), 2, False)
      sRATE_OUT_AMT = Format_Number(mArray.data(i, CONST_RATE_OUT_AMT), 2, False)
      If Not SASDAddVar_Array(gSASc, pSASD, "EQ_TYPE_CODE", sEQ_TYPE_CODE, sROWS) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "RENT_GROUP_CODE", sRENT_GROUP_CODE, sROWS) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "RENT_TYPE_CODE", sRENT_TYPE_CODE, sROWS) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "RATE_IN_AMT", sRATE_IN_AMT, sROWS) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSASc, pSASD, "RATE_OUT_AMT", sRATE_OUT_AMT, sROWS) Then GoTo BEFORE_EXIT
      sROWS = sROWS + 1
   Next i
   
   sRATE_DRV_ID = Trim$(mRateDrvID)
   sDOC_NO = Trim$(txtDocNo.Text)
  
   sDOC_DATE = Trim$(DateDMY2YMD(mskDate(0).Text))
   sEFF_DATE = Trim$(DateDMY2YMD(mskDate(1).Text))
   
   sREMARK = Trim$(txtRemark.Text)
   
   If Not SASDAddVar(gSASc, pSASD, "DOC_NO", sDOC_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DOC_DATE", sDOC_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "EFF_DATE", sEFF_DATE) Then GoTo BEFORE_EXIT
   If Trim$(sREMARK) <> "" Then If Not SASDAddVar(gSASc, pSASD, "REMARK", sREMARK) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ROWS", sROWS) Then GoTo BEFORE_EXIT

   Input_InsVarData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Input_InsVarData")
   Err.Raise gErrhandler.LastErrNo, "Input_InsVarData", gErrhandler.LastErrMsg
End Function
Private Sub MycmdDelete_Click()
On Error GoTo ErrHandle
Dim sDetail As String
   
   sDetail = Replace(TITLE_NAME, "ข้อมูล", "")
   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      mLock.UnlockUI: If txtDocNo.Enabled Then txtDocNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   Screen.MousePointer = vbHourglass
   
   If Not DeleteData Then GoTo BEFORE_EXIT
   iMode = Initial
   'Call SetMode(Me, iMode)
   Call manageObjectHead(Initial)
   Call manageObjectDetail(Accept)
   Call manageButtonHead(Initial)
   Call manageButtonDetail(Accept)
   Call SetModeLocal(iMode)
   Call ClearField
   mLock.UnlockUI: If txtDocNo.Enabled Then txtDocNo.SetFocus
   
   Screen.MousePointer = vbDefault

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MycmdDelete_Click")
   Err.Raise gErrhandler.LastErrNo, "MycmdDelete_Click", gErrhandler.LastErrMsg
End Sub
Private Function DeleteData() As Boolean
On Error GoTo ErrHandle
Dim sData As String
Dim pSASD As Long
Dim rcode As Long

Dim sRATE_DRV_ID As String: Dim sEFF_DATE As String

   DeleteData = False

   sRATE_DRV_ID = Trim$(mRateDrvID)
   sEFF_DATE = Trim$(DateDMY2YMD(mskDate(1).Text))

   pSASD = gSASc.SASDAlloc

   'Input Data
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASD, "RATE_DRV_ID", sRATE_DRV_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "EFF_DATE", sEFF_DATE) Then GoTo BEFORE_EXIT

   ' *** Call Service ***
   If Not CallService(gSASc, "E2_DelRateDrive", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Delete(gSASc, rcode) Then GoTo BEFORE_EXIT

   DeleteData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function
Private Sub txtEqTypeCode_Change()
On Error GoTo ErrHandle

   txtEqTypeName.Text = ""
   txtRentGroupCode.Text = ""
   txtRentGroupName.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEqTypeCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtEqTypeCode_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtEqTypeCode)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEqTypeCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtEqTypeCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If KeyCode = 13 Then
      If Trim$(txtEqTypeCode.Text) = "" Then GoTo BEFORE_EXIT
      If Not ValidateEqType Then GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEqTypeCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRentGroupCode_Change()
On Error GoTo ErrHandle

   txtRentGroupName.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRentGroupCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtRentGroupCode_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtRentGroupCode)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRentGroupCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtRentGroupCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Trim$(txtRentGroupCode.Text) = "" Then GoTo BEFORE_EXIT
   If KeyCode = 13 Then
      If Not ValidateEqType Then txtEqTypeName.Text = "":   GoTo BEFORE_EXIT
      If Not ValidateRentGroup Then txtRentGroupName.Text = "": GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRentGroupCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function ValidateEqType() As Boolean
On Error GoTo ErrHandle
Dim sEngName As String

   ValidateEqType = False
   
   If Not Validate_Engid(txtEqTypeCode.Text, lblEqType.Caption) Then
      mLock.UnlockUI: If txtEqTypeCode.Enabled Then txtEqTypeCode.SetFocus
      GoTo BEFORE_EXIT
   End If
'11/06/2004 Parinya
'   If Trim$(txtEng_id.Text) <> Trim$(mEQ_TYPE_CODE_OLD) Then
      If Not LoadData_Engid(txtEqTypeCode.Text, sEngName, lblEqType.Caption, True) Then
         mLock.UnlockUI: If txtEqTypeCode.Enabled Then txtEqTypeCode.SetFocus
         GoTo BEFORE_EXIT
      End If
      txtEqTypeName.Text = sEngName
'   Else
'      txtEng_name.Text = mEQ_TYPE_NAME_OLD
'   End If
   

   ValidateEqType = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData_id")
   Err.Raise gErrhandler.LastErrNo, "ValidateData_id", gErrhandler.LastErrMsg
End Function
Private Function ValidateRentGroup() As Boolean
On Error GoTo ErrHandle
Dim sRent_name As String

   ValidateRentGroup = False
   
   If Not Validate_RentGroup(txtRentGroupCode.Text, lblRentGroup.Caption) Then
      mLock.UnlockUI: If txtRentGroupCode.Enabled Then txtRentGroupCode.SetFocus
      GoTo BEFORE_EXIT
   End If
'11/06/2004 Parinya
'   If Trim$(txtRent_group.Text) <> Trim$(mRENT_GROUP_CODE_OLD) Then
      If Not LoadDataRent_id(txtEqTypeCode.Text, txtRentGroupCode.Text, lblRentGroup.Caption, sRent_name, True) Then
         mLock.UnlockUI: If txtRentGroupCode.Enabled Then txtRentGroupCode.SetFocus
         GoTo BEFORE_EXIT
      End If
      mRentGroupNameTmp = sRent_name
      txtRentGroupName.Text = mRentGroupNameTmp
'   Else
'      txtRent_group_name.Text = mRENT_GROUP_NAME_OLD
'   End If
   
   ValidateRentGroup = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData_id")
   Err.Raise gErrhandler.LastErrNo, "ValidateData_id", gErrhandler.LastErrMsg
End Function

Private Sub SetModeLocal(pMode As Enum_ScrMode)
On Error GoTo ErrHandle
   If pMode = Add Then
      cmdLastRate.Visible = True
      cmdLastRate.Enabled = True
   Else
      cmdLastRate.Visible = False
      cmdLastRate.Enabled = False
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetModeLocal")
   Err.Raise gErrhandler.LastErrNo, "SetModeLocal", gErrhandler.LastErrMsg
End Sub

Private Function GetLastRate() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim pSout As Long
   Dim nRows As Long
   Dim nCols As Long
   Dim pData() As String
   Dim pDataReturn() As String
   Dim i As Long
   Dim sTmp1 As String
   Dim sTmp2 As String
   
   sTmp1 = ""
   sTmp2 = ""
   
   GetLastRate = False
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   ' *** Call Service ***
   If Not CallService(gSASc, "E2_GetLastRateDrive", pSASD, pSout, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Get(gSASc, pSout, , , , lblEqType.Caption) Then GoTo BEFORE_EXIT

   nRows = SASDGetValue(gSASc, pSout, ROW_COUNT)
   nCols = SASDGetValue(gSASc, pSout, COL_COUNT)
   ReDim pDataReturn(nCols - 1) As String
   ReDim pData(CONST_COL_COUNT - 1) As String
   For i = 0 To nRows - 1
      Call GetData_Record_Array(gSASc, pSout, pDataReturn, i)
         
     If sTmp1 <> pDataReturn(0) Or sTmp2 <> pDataReturn(2) Then
         pData(CONST_EQ_TYPE_CODE_AND_RENT_GROUP_CODE) = pDataReturn(0) & "-" & pDataReturn(2)
         pData(CONST_RENT_GROUP_NAME) = pDataReturn(4)
         sTmp1 = pDataReturn(0)
         sTmp2 = pDataReturn(2)
     Else
         pData(CONST_EQ_TYPE_CODE_AND_RENT_GROUP_CODE) = ""
         pData(CONST_RENT_GROUP_NAME) = ""
      End If
      
      pData(CONST_RENT_TYPE_NAME) = pDataReturn(5)
      pData(CONST_RATE_IN_AMT) = FormatNumber(pDataReturn(6), 2, True)
      pData(CONST_RATE_OUT_AMT) = FormatNumber(pDataReturn(7), 2, True)
            
      pData(CONST_EQ_TYPE_CODE_TMP) = pDataReturn(0)
      pData(CONST_EQ_TYPE_NAME_TMP) = pDataReturn(1)
      pData(CONST_RENT_GROUP_CODE_TMP) = pDataReturn(2)
      pData(CONST_RENT_GROUP_NAME_TMP) = pDataReturn(3)
      pData(CONST_RENT_TYPE_CODE_TMP) = pDataReturn(4)

      mArray.Add pData
   Next i
   mGridEX.Rebind
   
   GetLastRate = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetLastRate")
   Err.Raise gErrhandler.LastErrNo, "GetLastRate", gErrhandler.LastErrMsg
End Function
Private Sub ForeverLocked()
On Error GoTo ErrHandle

   txtCreateUser.Locked = True
   txtCreateDate.Locked = True
   txtUpdateUser.Locked = True
   txtUpdateDate.Locked = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ForeverLocked")
   Err.Raise gErrhandler.LastErrNo, "ForeverLocked", gErrhandler.LastErrMsg
End Sub

Private Sub manageObjectHead(ByVal sMode As Enum_ScrMode)
On Error GoTo ErrHandle

   If sMode = Add Or sMode = edit Then
      txtDocNo.Enabled = True
      cmdDocNo.Enabled = False
      mskDate(0).Enabled = True
      cmdDate(0).Enabled = True
      mskDate(1).Enabled = True
      cmdDate(1).Enabled = True
      txtRemark.Enabled = True
   ElseIf sMode = Ready Then
      txtDocNo.Enabled = True
      cmdDocNo.Enabled = cBoolTag(cmdDocNo.tag)
      mskDate(0).Enabled = True
      cmdDate(0).Enabled = True
      mskDate(1).Enabled = True
      cmdDate(1).Enabled = True
      txtRemark.Enabled = True
   ElseIf sMode = Initial Then
      txtDocNo.Enabled = True
      cmdDocNo.Enabled = cBoolTag(cmdDocNo.tag)
      mskDate(0).Enabled = False
      cmdDate(0).Enabled = False
      mskDate(1).Enabled = False
      cmdDate(1).Enabled = False
      txtRemark.Enabled = False
   Else
      txtDocNo.Enabled = False
      cmdDocNo.Enabled = False
      mskDate(0).Enabled = False
      cmdDate(0).Enabled = False
      mskDate(1).Enabled = False
      cmdDate(1).Enabled = False
      txtRemark.Enabled = False
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "manageObjectHead")
   Err.Raise gErrhandler.LastErrNo, "manageObjectHead", gErrhandler.LastErrMsg
End Sub


Private Sub manageObjectDetail(ByVal sMode As Enum_ScrMode)
On Error GoTo ErrHandle

   If sMode = Add Or sMode = edit Then
      Frame4.Enabled = True
      txtEqTypeCode.Enabled = True
      cmdEqType.Enabled = True
      txtRentGroupCode.Enabled = True
      cmdRentGroup.Enabled = True
      cboRentType.Enabled = True
      txtRateInAmt.Enabled = True
      txtRateOutAmt.Enabled = True
   ElseIf sMode = Ready Then
      Frame4.Enabled = True
      txtEqTypeCode.Enabled = True
      cmdEqType.Enabled = True
      txtRentGroupCode.Enabled = True
      cmdRentGroup.Enabled = True
      cboRentType.Enabled = True
      txtRateInAmt.Enabled = True
      txtRateOutAmt.Enabled = True
'   ElseIf sMode = Initial Then
'      txtEqTypeCode.enabled = True
'      cmdEqType.enabled = True
'      txtRentGroupCode.enabled = True
'      cmdRentGroup.enabled = True
'      cboRentType.enabled = False
'      txtRateInAmt.enabled = True
'      txtRateOutAmt.enabled = True
   Else
      'Frame4.enabled = False
      txtEqTypeCode.Enabled = False
      cmdEqType.Enabled = False
      txtRentGroupCode.Enabled = False
      cmdRentGroup.Enabled = False
      cboRentType.Enabled = False
      txtRateInAmt.Enabled = False
      txtRateOutAmt.Enabled = False
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "manageObjectDetail")
   Err.Raise gErrhandler.LastErrNo, "manageObjectDetail", gErrhandler.LastErrMsg
End Sub


Private Sub manageButtonHead(ByVal sMode As Enum_ScrMode)
On Error GoTo ErrHandle

   If sMode = Add Or sMode = edit Then
      Frame4.Enabled = True
      If sMode = Add Then
         cmdAdd.Visible = True
         cmdAdd.Enabled = False
         cmdEdit.Visible = False
         cmdEdit.Enabled = False
      Else
         cmdAdd.Visible = False
         cmdAdd.Enabled = False
         cmdEdit.Visible = True
         cmdEdit.Enabled = False
      End If
      cmdDelete.Visible = False
      cmdDelete.Enabled = False
      cmdSearch.Visible = False
      cmdSearch.Enabled = False
      cmdPrint.Visible = False
      cmdPrint.Enabled = False
      cmdImportFile.Visible = False
      cmdImportFile.Enabled = False
      cmdExportFile.Visible = False
      cmdExportFile.Enabled = False
      cmdSave.Visible = True
      cmdSave.Enabled = True
      cmdCancel.Visible = True
      cmdCancel.Enabled = True
      cmdExit.Visible = False
      cmdExit.Enabled = False
      
      cmdSave.Left = 9000
      cmdCancel.Left = 10380
      
   ElseIf sMode = Ready Then
      Frame4.Enabled = True
      cmdAdd.Visible = True
      cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
      cmdEdit.Visible = True
      cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
      cmdDelete.Visible = True
      cmdDelete.Enabled = cBoolTag(cmdDelete.tag)
      cmdSearch.Visible = True
      cmdSearch.Enabled = cBoolTag(cmdSearch.tag)
      cmdImportFile.Visible = True
      cmdImportFile.Enabled = cBoolTag(cmdImportFile.tag)
      cmdExportFile.Visible = True
      cmdExportFile.Enabled = cBoolTag(cmdExportFile.tag)
      cmdPrint.Visible = True
      cmdPrint.Enabled = cBoolTag(cmdPrint.tag)
      cmdSave.Visible = False
      cmdSave.Enabled = False
      cmdCancel.Visible = False
      cmdCancel.Enabled = False
      cmdExit.Visible = True
      cmdExit.Enabled = True
   
   ElseIf sMode = Initial Then
      Frame4.Enabled = True
      cmdAdd.Visible = True
      cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
      cmdEdit.Visible = False
      cmdEdit.Enabled = False
      cmdDelete.Visible = False
      cmdDelete.Enabled = False
      cmdSearch.Visible = True
      cmdSearch.Enabled = cBoolTag(cmdSearch.tag)
      cmdPrint.Visible = False
      cmdPrint.Enabled = False
      cmdImportFile.Visible = True
      cmdImportFile.Enabled = cBoolTag(cmdImportFile.tag)
      cmdExportFile.Visible = False
      cmdExportFile.Enabled = False
      cmdSave.Visible = False
      cmdSave.Enabled = False
      cmdCancel.Visible = False
      cmdCancel.Enabled = False
      cmdExit.Visible = True
      cmdExit.Enabled = True

   Else 'Mode Enable = False
      Frame4.Enabled = True
      cmdAdd.Visible = False
      cmdAdd.Enabled = False
      cmdEdit.Visible = False
      cmdEdit.Enabled = False
      cmdDelete.Visible = False
      cmdDelete.Enabled = False
      cmdSearch.Visible = False
      cmdSearch.Enabled = False
      cmdPrint.Visible = False
      cmdPrint.Enabled = False
      cmdImportFile.Visible = False
      cmdImportFile.Enabled = False
      cmdExportFile.Visible = False
      cmdExportFile.Enabled = False
      cmdSave.Visible = False
      cmdSave.Enabled = False
      cmdCancel.Visible = False
      cmdCancel.Enabled = False
      cmdExit.Visible = False
      cmdExit.Enabled = False
   
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "manageButtonHead")
   Err.Raise gErrhandler.LastErrNo, "manageButtonHead", gErrhandler.LastErrMsg
End Sub


Private Sub manageButtonDetail(ByVal sMode As Enum_ScrMode)
On Error GoTo ErrHandle
   Dim i As Long

   If sMode = Add Or sMode = edit Then

      If sMode = Add Then
         cmdDetailAdd.Visible = True
         cmdDetailAdd.Enabled = False
         cmdDetailEdit.Visible = False
         cmdDetailEdit.Enabled = False
         
         cmdDetailAdd.Top = 300
         cmdDetailAdd.Left = 9375

      End If
      
      cmdDetailDel.Visible = False
      cmdDetailDel.Enabled = False
      cmdDetailSave.Visible = True
      cmdDetailSave.Enabled = True
      cmdDetailCancel.Visible = True
      cmdDetailCancel.Enabled = True
      
      cmdDetailSave.Left = 9375
      cmdDetailSave.Top = 660
      cmdDetailCancel.Left = 9375
      cmdDetailCancel.Top = 1020
      
   ElseIf sMode = Initial Then
      cmdDetailAdd.Visible = True
      cmdDetailAdd.Enabled = True
      cmdDetailEdit.Visible = True
      cmdDetailEdit.Enabled = False
      cmdDetailDel.Visible = True
      cmdDetailDel.Enabled = False
      
      cmdDetailSave.Visible = False
      cmdDetailSave.Enabled = False
      cmdDetailCancel.Visible = False
      cmdDetailCancel.Enabled = False
      
      cmdDetailAdd.Top = 300
      cmdDetailEdit.Top = 660
      
   ElseIf sMode = Ready Then
      cmdDetailAdd.Visible = True
      cmdDetailAdd.Enabled = True
      cmdDetailEdit.Visible = True
      cmdDetailEdit.Enabled = True
      cmdDetailDel.Visible = True
      cmdDetailDel.Enabled = True
      
      cmdDetailSave.Visible = False
      cmdDetailSave.Enabled = False
      cmdDetailCancel.Visible = False
      cmdDetailCancel.Enabled = False
      
      cmdDetailAdd.Top = 300
      cmdDetailEdit.Top = 660
   Else
      cmdDetailAdd.Visible = True
      cmdDetailAdd.Enabled = False
      cmdDetailEdit.Visible = True
      cmdDetailEdit.Enabled = False
      cmdDetailDel.Visible = True
      cmdDetailDel.Enabled = False
      
      cmdDetailSave.Visible = False
      cmdDetailSave.Enabled = False
      cmdDetailCancel.Visible = False
      cmdDetailCancel.Enabled = False
      
      cmdDetailAdd.Top = 300
      cmdDetailEdit.Top = 660
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "manageButtonDetail")
   Err.Raise gErrhandler.LastErrNo, "manageButtonDetail", gErrhandler.LastErrMsg
End Sub
