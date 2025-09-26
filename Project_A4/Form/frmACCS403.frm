VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS403 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7245
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11970
   LinkTopic       =   "Form1"
   ScaleHeight     =   7245
   ScaleWidth      =   11970
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdConfirm 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ยืนยัน"
      Height          =   375
      Left            =   5520
      TabIndex        =   47
      Top             =   6720
      Width           =   1335
   End
   Begin GridEX20.GridEX grdData 
      Height          =   3405
      Left            =   90
      TabIndex        =   45
      Top             =   1560
      Width           =   11535
      _ExtentX        =   20346
      _ExtentY        =   6006
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      PreviewRowLines =   3
      TabKeyBehavior  =   1
      HideSelection   =   2
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      SelectionStyle  =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmACCS403.frx":0000
      FormatStyle(2)  =   "frmACCS403.frx":015C
      FormatStyle(3)  =   "frmACCS403.frx":020C
      FormatStyle(4)  =   "frmACCS403.frx":02C0
      FormatStyle(5)  =   "frmACCS403.frx":0398
      FormatStyle(6)  =   "frmACCS403.frx":0450
      FormatStyle(7)  =   "frmACCS403.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmACCS403.frx":0550
   End
   Begin VB.Frame Frame5 
      BackColor       =   &H00FFFFFF&
      Height          =   1305
      Left            =   90
      TabIndex        =   30
      Top             =   4920
      Width           =   11535
      Begin VB.CommandButton cmdSrhUnit 
         Caption         =   "..."
         Enabled         =   0   'False
         Height          =   315
         Left            =   9180
         TabIndex        =   48
         TabStop         =   0   'False
         Top             =   900
         Width           =   375
      End
      Begin VB.CommandButton cmdAddDetail 
         Caption         =   "เพิ่มรายการ"
         Height          =   285
         Left            =   10125
         TabIndex        =   32
         Top             =   180
         Width           =   1335
      End
      Begin VB.CommandButton cmdSrhBuildNo 
         Caption         =   "..."
         Enabled         =   0   'False
         Height          =   315
         Left            =   3660
         TabIndex        =   31
         TabStop         =   0   'False
         Top             =   180
         Width           =   375
      End
      Begin EMS.SmartTextBox txtBuildExName 
         Height          =   315
         Left            =   2145
         TabIndex        =   35
         Top             =   540
         Width           =   7410
         _ExtentX        =   13070
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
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
         Left            =   8325
         TabIndex        =   36
         Top             =   900
         Width           =   810
         _ExtentX        =   1429
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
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
      Begin EMS.SmartTextBox txtBuildExUsefulLife 
         Height          =   315
         Left            =   2145
         TabIndex        =   37
         Top             =   900
         Width           =   570
         _ExtentX        =   1005
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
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
      Begin EMS.SmartTextBox txtBuildExPrice 
         Height          =   315
         Left            =   4995
         TabIndex        =   38
         Top             =   900
         Width           =   1380
         _ExtentX        =   2434
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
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
      Begin EMS.SmartTextBox txtBuildNo 
         Height          =   315
         Left            =   2145
         TabIndex        =   39
         Top             =   180
         Width           =   1470
         _ExtentX        =   2593
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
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
      Begin VB.CommandButton cmdEditDetail 
         Caption         =   "แก้ไขรายการ"
         Height          =   285
         Left            =   10125
         TabIndex        =   33
         Top             =   495
         Width           =   1335
      End
      Begin VB.CommandButton cmdSaveDetail 
         Caption         =   "บันทึกรายการ"
         Height          =   285
         Left            =   10140
         TabIndex        =   50
         Top             =   510
         Width           =   1335
      End
      Begin VB.CommandButton cmdDeleteDetail 
         Caption         =   "ลบรายการ"
         Height          =   285
         Left            =   10125
         TabIndex        =   34
         Top             =   810
         Width           =   1335
      End
      Begin VB.CommandButton cmdCancelDetail 
         Caption         =   "ยกเลิกรายการ"
         Height          =   285
         Left            =   10140
         TabIndex        =   49
         Top             =   825
         Width           =   1335
      End
      Begin EMS.SmartTextBox txtBuildName 
         Height          =   315
         Left            =   4095
         TabIndex        =   51
         Top             =   180
         Width           =   5460
         _ExtentX        =   9631
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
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
      Begin VB.Label lblBuildExUsefulLife 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "อายุการใช้งาน(ปี)"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   870
         TabIndex        =   44
         Top             =   960
         Width           =   1200
      End
      Begin VB.Label lblBuildExPrice 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ราคา"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   4575
         TabIndex        =   43
         Top             =   960
         Width           =   345
      End
      Begin VB.Label lblUnitName 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "หน่วยนับ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   7590
         TabIndex        =   42
         Top             =   960
         Width           =   645
      End
      Begin VB.Label lblBuildExName 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ชื่อครุภัณฑ์"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1320
         TabIndex        =   41
         Top             =   600
         Width           =   750
      End
      Begin VB.Label lblBuildNo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "หมายเลขครุภัณฑ์"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   870
         TabIndex        =   40
         Top             =   240
         Width           =   1200
      End
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6675
      Left            =   0
      TabIndex        =   7
      Top             =   0
      Width           =   11715
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         Caption         =   "รายละเอียดเอกสาร"
         Height          =   1380
         Left            =   90
         TabIndex        =   17
         Top             =   120
         Width           =   11535
         Begin VB.CommandButton cmdSrhDocEx 
            Caption         =   "..."
            Enabled         =   0   'False
            Height          =   330
            Left            =   3870
            TabIndex        =   21
            TabStop         =   0   'False
            Top             =   210
            Width           =   375
         End
         Begin VB.CommandButton cmdDocExRxDate 
            Height          =   330
            Left            =   10080
            Style           =   1  'Graphical
            TabIndex        =   20
            TabStop         =   0   'False
            Top             =   210
            Width           =   375
         End
         Begin VB.CommandButton cmdDocExDate 
            Height          =   330
            Left            =   7440
            Style           =   1  'Graphical
            TabIndex        =   19
            TabStop         =   0   'False
            Top             =   210
            Width           =   375
         End
         Begin VB.ComboBox cboDocExType 
            Height          =   315
            Left            =   2250
            Style           =   2  'Dropdown List
            TabIndex        =   18
            Top             =   585
            Width           =   5595
         End
         Begin EMS.SmartTextBox txtDocExNo 
            Height          =   315
            Left            =   2250
            TabIndex        =   22
            Top             =   218
            Width           =   1590
            _ExtentX        =   2805
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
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
         Begin MSMask.MaskEdBox mskDocExDate 
            Height          =   315
            Left            =   6285
            TabIndex        =   23
            Top             =   218
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtRemark 
            Height          =   315
            Left            =   2250
            TabIndex        =   24
            Top             =   930
            Width           =   8220
            _ExtentX        =   14499
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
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
         Begin MSMask.MaskEdBox mskDocExRxDate 
            Height          =   315
            Left            =   8910
            TabIndex        =   46
            Top             =   218
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin VB.Label lblRemark 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "หมายเหตุ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1500
            TabIndex        =   29
            Top             =   990
            Width           =   675
         End
         Begin VB.Label lblDocExRxDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ตรวจรับ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   7950
            TabIndex        =   28
            Top             =   278
            Width           =   885
         End
         Begin VB.Label lblDocExDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่เอกสารลงทะเบียนคุม"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   4410
            TabIndex        =   27
            Top             =   278
            Width           =   1800
         End
         Begin VB.Label lblDocExNo 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่เอกสารลงทะเบียนคุม"
            ForeColor       =   &H000000FF&
            Height          =   195
            Left            =   330
            TabIndex        =   26
            Top             =   285
            Width           =   1845
         End
         Begin VB.Label Label8 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประเภทเอกสาร"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1095
            TabIndex        =   25
            Top             =   645
            Width           =   1080
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   495
         Left            =   60
         TabIndex        =   8
         Top             =   6150
         Width           =   11535
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   600
            TabIndex        =   9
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
         Begin EMS.SmartTextBox txtCreateDate 
            Height          =   315
            Left            =   3300
            TabIndex        =   10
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
            TabIndex        =   11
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
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9300
            TabIndex        =   12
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
         Begin VB.Label Label6 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5520
            TabIndex        =   16
            Top             =   165
            Width           =   735
         End
         Begin VB.Label Label5 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8340
            TabIndex        =   15
            Top             =   165
            Width           =   915
         End
         Begin VB.Label Label4 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2640
            TabIndex        =   14
            Top             =   165
            Width           =   855
         End
         Begin VB.Label Label2 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   60
            TabIndex        =   13
            Top             =   165
            Width           =   555
         End
      End
   End
   Begin VB.CommandButton cmdSearch 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4140
      TabIndex        =   6
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10380
      TabIndex        =   5
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9000
      TabIndex        =   4
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2760
      TabIndex        =   3
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1380
      TabIndex        =   2
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   1
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   0
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancelConfirm 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ยกเลิกยืนยัน"
      Height          =   375
      Left            =   5520
      TabIndex        =   52
      Top             =   6720
      Width           =   1335
   End
End
Attribute VB_Name = "frmACCS403"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS403"
Private Const SCREEN_ID = "ACCS403"
Private Const TITLE_NAME = "ลงทะเบียนคุมสินทรัพย์ กลุ่มอาคารสถานที่ กรณีต่อเติมอาคาร"

Private Enum GCOL
   C_REG_BUILD_EX_DOC_D_ID = 0
   C_BUILD_ID
   C_ORDER
   C_BUILD_NO
   C_BUILD_NAME
   C_BUILD_EX_NAME
   C_BUILD_EX_USEFUL_LIFE
   C_UNIT_ID
   C_UNIT_NAME
   C_PRICE
   C_COUNT
End Enum

Private mFirstLoad As Boolean

Private mDocExNO As String
Private mRegBuildExDocID As String
Private mOrgID As String
Private mDocExType As String
Private mDocExStatus As String

Private MainMode As Enum_ScrMode
Private DetailMode As Enum_ScrMode

Private mCGridEX As CGridEX
Private mCArray As CgrdArray

Private Const SERVICE_OPTION As String = "E"


'##################################################################
'#                                                                #
'#                        FUNCTION ZONE                           #
'#                                                                #
'##################################################################

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, True, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "D_ID", 1, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "B_ID", 1, jgexAlignCenter, , , False)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขครุภัณฑ์", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "B_NAME", 1, jgexAlignCenter, , , False)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อครุภัณฑ์", 7, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อายุการใช้งาน (ปี)", 2, jgexAlignRight)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UNIT_ID", 1, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 2, jgexAlignLeft)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคา", 3, jgexAlignRight)
   
   m_TotalWidth = 17
   
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, GRID_ROW_HEADER_WIDTH)
   Call mCArray.init(GCOL.C_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub LoadDataComboBox()
On Error GoTo ErrHandle

   cboDocExType.Clear
   
   cboDocExType.AddItem "ใบส่งพัสดุและการโอนย้ายเครื่องจักร - ยานพาหนะ (พ.1-26)"
   cboDocExType.AddItem "ใบสั่งซื้อ/สั่งจ้าง (พ.1-28)"
   cboDocExType.AddItem "สัญญาซื้อขาย"
   
   cboDocExType.listindex = -1

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataComboBox")
   Err.Raise gErrhandler.LastErrNo, "LoadDataComboBox", gErrhandler.LastErrMsg
End Sub

Private Function GetBuildExData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sServiceName As String
Dim i As Integer
Dim Rowcount As Integer
Dim pData() As String
Dim cls As clsPipeData
GetBuildExData = False

Dim DocType As String

   sServiceName = "A4_GetRegBuildingExDoc"
   mDocExNO = IIf(mDocExNO = "", Trim$(txtDocExNo.Text), mDocExNO)
   
   mCArray.Clear
   mCGridEX.Rebind

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", mDocExNO) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   txtDocExNo.Text = SASDGetValue(gSaSc, rcode, "DOC_NO")
   mDocExNO = SASDGetValue(gSaSc, rcode, "DOC_NO")
   
   mskDocExDate.Text = ThaiDate(SASDGetValue(gSaSc, rcode, "DOC_DATE"))
   mskDocExRxDate.Text = ThaiDate(SASDGetValue(gSaSc, rcode, "RECEIVE_DATE"))
   
   mDocExStatus = SASDGetValue(gSaSc, rcode, "DOC_STATUS")
   mRegBuildExDocID = SASDGetValue(gSaSc, rcode, "REG_BUILD_EX_DOC_ID")
   
   DocType = SASDGetValue(gSaSc, rcode, "DOC_TYPE")
   cboDocExType.listindex = val(DocType) - 1
   
   txtRemark.Text = SASDGetValue(gSaSc, rcode, "REMARK")
   
   txtCreateUser.Text = SASDGetValue(gSaSc, rcode, "CREATE_USER")
   txtCreateDate.Text = ThaiDate(SASDGetValue(gSaSc, rcode, "CREATE_DATETIME"))
   txtUpdateUser.Text = SASDGetValue(gSaSc, rcode, "UPDATE_USER")
   txtUpdateDate.Text = ThaiDate(SASDGetValue(gSaSc, rcode, "UPDATE_DATETIME"))
  
   Rowcount = val(SASDGetValue(gSaSc, rcode, "D_ROW_COUNT"))
   Set cls = New clsPipeData
   With cls
   
      Call .init(gSaSc, columnpipe, Rowcount, GCOL.C_COUNT, rcode)
      
      Call .SetValue(GCOL.C_REG_BUILD_EX_DOC_D_ID, "REG_BUILD_EX_DOC_D_ID")
      Call .SetValue(GCOL.C_BUILD_ID, "BUILD_ID")
      
      Call .SetValue(GCOL.C_BUILD_NO, "BUILD_NO")
      Call .SetValue(GCOL.C_BUILD_NAME, "BUILD_NAME")
      Call .SetValue(GCOL.C_BUILD_EX_NAME, "BUILD_EX_NAME")
   
      Call .SetValue(GCOL.C_BUILD_EX_USEFUL_LIFE, "BUILD_EX_USEFUL_LIFE")
      Call .SetValue(GCOL.C_PRICE, "PRICE")
      Call .SetValue(GCOL.C_UNIT_ID, "UNIT_ID")
      Call .SetValue(GCOL.C_UNIT_NAME, "UNIT_SHORT_NAME")
      
      ReDim pData(GCOL.C_COUNT) As String
      
      For i = 0 To Rowcount - 1
         pData(GCOL.C_REG_BUILD_EX_DOC_D_ID) = .GetValue(GCOL.C_REG_BUILD_EX_DOC_D_ID)
         pData(GCOL.C_BUILD_ID) = .GetValue(GCOL.C_BUILD_ID)
         pData(GCOL.C_ORDER) = i + 1
         pData(GCOL.C_BUILD_NO) = .GetValue(GCOL.C_BUILD_NO)
         pData(GCOL.C_BUILD_NAME) = .GetValue(GCOL.C_BUILD_NAME)
         
         pData(GCOL.C_BUILD_EX_NAME) = .GetValue(GCOL.C_BUILD_EX_NAME)
         pData(GCOL.C_BUILD_EX_USEFUL_LIFE) = .GetValue(GCOL.C_BUILD_EX_USEFUL_LIFE)
         
         pData(GCOL.C_UNIT_ID) = .GetValue(GCOL.C_UNIT_ID)
         pData(GCOL.C_UNIT_NAME) = .GetValue(GCOL.C_UNIT_NAME)
         pData(GCOL.C_PRICE) = Format_Number(.GetValue(GCOL.C_PRICE))
         
         mCArray.Add pData
      Next i
      
      mCGridEX.Rebind
   
   End With
   
   mDocExNO = txtDocExNo.Text
   
   grdData.row = 1
   Call FillDetailData

GetBuildExData = True
BEFORE_EXIT:
Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetBuildExData")
   Err.Raise gErrhandler.LastErrNo, "GetBuildExData", gErrhandler.LastErrMsg
End Function

Private Function GetRegDocExID() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sServiceName As String
Dim Rowcount As Integer
Dim pData() As String
Dim cls As clsPipeData

Dim i As Integer

GetRegDocExID = False

Dim sDocNo As String

   sServiceName = "A4_SrhRegDoc"
   sDocNo = txtDocExNo.Text
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", "E") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", sDocNo) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   Rowcount = SASDGetValue(gSaSc, rcode, row_count)
   
   If Rowcount > 1 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblDocExNo.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtDocExNo.Visible And txtDocExNo.Enabled Then
         txtDocExNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   mRegBuildExDocID = GetParam(SASDGetValue(gSaSc, rcode, "REG_DOC_ID"), 1, False)
   
GetRegDocExID = True

BEFORE_EXIT:
Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function ConfirmToDB() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sServiceName As String

ConfirmToDB = False

   sServiceName = "A4_ConfRegAssetDoc"
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", "E") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REG_ASSET_DOC_ID", mRegBuildExDocID) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, edit_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT

ConfirmToDB = True

BEFORE_EXIT:
Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "ConfirmToDB")
   Err.Raise gErrhandler.LastErrNo, "ConfirmToDB", gErrhandler.LastErrMsg
End Function

Private Function DeleteToDB() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sServiceName As String

DeleteToDB = False

   sServiceName = "A4_DelRegBuildingExDoc"
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "REG_BUILD_EX_DOC_ID", mRegBuildExDocID) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Delete_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Delete(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
DeleteToDB = True

BEFORE_EXIT:
Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteToDB")
   Err.Raise gErrhandler.LastErrNo, "DeleteToDB", gErrhandler.LastErrMsg
End Function

Private Function InsertToDB() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sServiceName As String

Dim i As Integer
Dim sDocNo As String
Dim sDocDate As String
Dim sReceiveDate As String
Dim sDocType As String
Dim sRemark As String
Dim sRecordCount As String

Dim sBuildID As String
Dim sBuildUsefulLife As String
Dim sPrice As String
Dim sUnitID As String
Dim sBuildName As String

Dim DupField As String

InsertToDB = False

   sServiceName = "A4_InsRegBuildingExDoc"
   
   sDocNo = Trim$(txtDocExNo.Text)
   sDocDate = DateDMY2YMD(mskDocExDate.Text)
   sReceiveDate = DateDMY2YMD(mskDocExRxDate.Text)
   sDocType = "0" & Trim$(str$(GetListIndexByText(cboDocExType) + 1))
   sRemark = Trim$(txtRemark.Text)
   
   sRecordCount = mCArray.ItemCount
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", sDocNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE", sDocDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RECEIVE_DATE", sReceiveDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_TYPE", sDocType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REMARK", sRemark) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "RECORD_CNT_N", sRecordCount) Then GoTo BEFORE_EXIT

   For i = 1 To mCArray.ItemCount
   
      sBuildID = mCArray(i, GCOL.C_BUILD_ID)
      sBuildUsefulLife = mCArray(i, GCOL.C_BUILD_EX_USEFUL_LIFE)
      sPrice = UnFormat_Number(mCArray(i, GCOL.C_PRICE))
      sUnitID = mCArray(i, GCOL.C_UNIT_ID)
      sBuildName = Trim$(mCArray(i, GCOL.C_BUILD_EX_NAME))
      
      If Not SASDAddVar_Array(gSaSc, pSASD, "BUILD_ID", sBuildID, i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "BUILD_EX_NAME", sBuildName, i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "BUILD_EX_USEFUL_LIFE", sBuildUsefulLife, i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "PRICE", sPrice, i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "UNIT_ID", sUnitID, i - 1) Then GoTo BEFORE_EXIT
      
   Next i
   
   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Add_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then
      DupField = SASDGetValue(gSaSc, rcode, "DUPLICATE_FIELD")
      If DupField = "DOC_NO" Then
         mLock.UnlockUI
         If txtDocExNo.Visible And txtDocExNo.Enabled Then
            txtDocExNo.SetFocus
         End If
      End If
      GoTo BEFORE_EXIT
   End If
   
   mDocExNO = txtDocExNo.Text
   mRegBuildExDocID = SASDGetValue(gSaSc, rcode, "REG_BUILD_EX_DOC_ID")

InsertToDB = True

BEFORE_EXIT:
Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "InsertToDB")
   Err.Raise gErrhandler.LastErrNo, "InsertToDB", gErrhandler.LastErrMsg
End Function

Private Function UpdateToDB() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sServiceName As String

Dim i As Integer
Dim sDocNo As String
Dim sDocDate As String
Dim sReceiveDate As String
Dim sDocType As String
Dim sRemark As String
Dim sRecordCount As String

Dim sBuildID As String
Dim sBuildUsefulLife As String
Dim sPrice As String
Dim sUnitID As String
Dim sBuildName As String

Dim DupField As String

UpdateToDB = False

   sServiceName = "A4_UpdRegBuildingExDoc"
   
   sDocNo = Trim$(txtDocExNo.Text)
   sDocDate = DateDMY2YMD(mskDocExDate.Text)
   sReceiveDate = DateDMY2YMD(mskDocExRxDate.Text)
   sDocType = "0" & Trim$(str$(GetListIndexByText(cboDocExType) + 1))
   sRemark = Trim$(txtRemark.Text)
   
   sRecordCount = mCArray.ItemCount
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "REG_BUILD_EX_DOC_ID", mRegBuildExDocID) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", sDocNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE", sDocDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RECEIVE_DATE", sReceiveDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_TYPE", sDocType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REMARK", sRemark) Then GoTo BEFORE_EXIT
      
   If Not SASDAddVar(gSaSc, pSASD, "RECORD_CNT_N", sRecordCount) Then GoTo BEFORE_EXIT

   For i = 1 To mCArray.ItemCount
   
      sBuildID = mCArray(i, GCOL.C_BUILD_ID)
      sBuildUsefulLife = mCArray(i, GCOL.C_BUILD_EX_USEFUL_LIFE)
      sPrice = UnFormat_Number(mCArray(i, GCOL.C_PRICE))
      sUnitID = mCArray(i, GCOL.C_UNIT_ID)
      sBuildName = Trim$(mCArray(i, GCOL.C_BUILD_EX_NAME))
      
      If Not SASDAddVar_Array(gSaSc, pSASD, "BUILD_ID", sBuildID, i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "BUILD_EX_NAME", sBuildName, i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "BUILD_EX_USEFUL_LIFE", sBuildUsefulLife, i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "PRICE", sPrice, i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "UNIT_ID", sUnitID, i - 1) Then GoTo BEFORE_EXIT
      
   Next i
   
   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Add_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then
      DupField = SASDGetValue(gSaSc, rcode, "DUPLICATE_FIELD")
      If DupField = "DOC_NO" Then
         mLock.UnlockUI
         If txtDocExNo.Visible And txtDocExNo.Enabled Then
            txtDocExNo.SetFocus
         End If
      End If
      GoTo BEFORE_EXIT
   End If
   
   mDocExNO = txtDocExNo.Text
   
UpdateToDB = True

BEFORE_EXIT:
Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateToDB")
   Err.Raise gErrhandler.LastErrNo, "UpdateToDB", gErrhandler.LastErrMsg
End Function

Private Function GetA4Building() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sServiceName As String

GetA4Building = False

   sServiceName = "A4_SrhAssetBuild"

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "BUILD_NO", txtBuildNo.Text) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   Rowcount = val(SASDGetValue(gSaSc, rcode, row_count))
   
   If Rowcount > 1 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblBuildNo.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtBuildNo.Visible And txtBuildNo.Enabled Then
         txtBuildNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   txtBuildNo.Text = GetParam(SASDGetValue(gSaSc, rcode, "BUILD_NO"), 1, False)
   txtBuildNo.tag = GetParam(SASDGetValue(gSaSc, rcode, "BUILD_ID"), 1, False)
   txtBuildName.Text = GetParam(SASDGetValue(gSaSc, rcode, "BUILD_NAME"), 1, False)

GetA4Building = True

BEFORE_EXIT:
Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetA4Building")
   Err.Raise gErrhandler.LastErrNo, "GetA4Building", gErrhandler.LastErrMsg
End Function

Private Function InsertToGrid() As Boolean
On Error GoTo ErrHandle
Dim pData() As String
ReDim pData(GCOL.C_COUNT) As String

Dim UnitID As String

InsertToGrid = False

   If Not ChkDupGridData(mCArray, txtBuildExName.Text, grdData.ItemCount + 1, GCOL.C_BUILD_EX_NAME) Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, lblBuildExName.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtBuildExName.Visible And txtBuildExName.Enabled Then
         txtBuildExName.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not A4_GetUnit("", "", CONST_BUILDING_UNIT_NAME, UnitID) Then GoTo BEFORE_EXIT
   
   pData(GCOL.C_BUILD_ID) = txtBuildNo.tag
   pData(GCOL.C_BUILD_NO) = txtBuildNo.Text
   pData(GCOL.C_BUILD_NAME) = Trim$(txtBuildName.Text)
   
   pData(GCOL.C_BUILD_EX_NAME) = Trim$(txtBuildExName.Text)
   
   pData(GCOL.C_BUILD_EX_USEFUL_LIFE) = Trim$(txtBuildExUsefulLife.Text)
   pData(GCOL.C_UNIT_ID) = UnitID
   pData(GCOL.C_UNIT_NAME) = txtUnitName.Text
   pData(GCOL.C_PRICE) = txtBuildExPrice.Text
   
   mCArray.Add pData
   
   Call ReAssignOrderNo
   
   mCGridEX.Rebind
   grdData.row = grdData.ItemCount

InsertToGrid = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InsertToGrid")
   Err.Raise gErrhandler.LastErrNo, "InsertToGrid", gErrhandler.LastErrMsg
End Function

Private Function UpdateToGrid() As Boolean
On Error GoTo ErrHandle
Dim UnitID As String
Dim pData() As String
ReDim pData(GCOL.C_COUNT) As String

UpdateToGrid = False

   If Not ChkDupGridData(mCArray, txtBuildExName.Text, grdData.row, GCOL.C_BUILD_EX_NAME) Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, lblBuildExName.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtBuildExName.Visible And txtBuildExName.Enabled Then
         txtBuildExName.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not A4_GetUnit("", "", CONST_BUILDING_UNIT_NAME, UnitID) Then GoTo BEFORE_EXIT
   
   mCArray(grdData.row, GCOL.C_BUILD_NO) = txtBuildNo.Text
   mCArray(grdData.row, GCOL.C_BUILD_ID) = txtBuildNo.tag
   
   mCArray(grdData.row, GCOL.C_BUILD_NAME) = Trim$(txtBuildName.Text)
   
   mCArray(grdData.row, GCOL.C_BUILD_EX_NAME) = Trim$(txtBuildExName.Text)
   
   mCArray(grdData.row, GCOL.C_BUILD_EX_USEFUL_LIFE) = Trim$(txtBuildExUsefulLife.Text)
   
   mCArray(grdData.row, GCOL.C_UNIT_ID) = UnitID
   mCArray(grdData.row, GCOL.C_UNIT_NAME) = txtUnitName.Text
   mCArray(grdData.row, GCOL.C_PRICE) = txtBuildExPrice.Text
   
   Call ReAssignOrderNo
   
   Call mCGridEX.Rebind

UpdateToGrid = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UpdateToGrid")
   Err.Raise gErrhandler.LastErrNo, "UpdateToGrid", gErrhandler.LastErrMsg
End Function

Private Function DeleteToGrid() As Boolean
On Error GoTo ErrHandle
DeleteToGrid = False

   If MsgBox(GetMsg(Delete_Data_Confirm, " รายการสินทรัพย์ กลุ่มอาคารสถานที่ กรณีต่อเติมอาคาร "), _
         vbYesNo + vbQuestion + vbDefaultButton2, _
         MSG_TITLE_QUESTION) = vbNo _
         Then GoTo BEFORE_EXIT
   
   mCArray.Remove grdData.row
   mCGridEX.Rebind
   
   Call ReAssignOrderNo
   
   If mCArray.ItemCount > 0 Then
      DetailMode = Ready
   Else
      DetailMode = initial
   End If
   
   Call SetDetailMode(DetailMode)

DeleteToGrid = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DeleteToGrid")
   Err.Raise gErrhandler.LastErrNo, "DeleteToGrid", gErrhandler.LastErrMsg
End Function

Private Sub InitCtrlProperty()
On Error GoTo ErrHandle
Dim TabIndex As Integer

   Call SetSmartTextBoxProperty(txtDocExNo, TabIndex, , , gMaxLengthDocNo)
   Call SetCtrlProperty(cmdSrhDocEx, TabIndex)
   
   Call SetMskEdBoxProperty(mskDocExDate, TabIndex, gConstMskDateFormat)
   Call SetCtrlProperty(cmdDocExDate, TabIndex)
   
   Call SetMskEdBoxProperty(mskDocExRxDate, TabIndex, gConstMskDateFormat)
   Call SetCtrlProperty(cmdDocExRxDate, TabIndex)
   
   Call SetCtrlProperty(cboDocExType, TabIndex)
   
   Call SetSmartTextBoxProperty(txtRemark, TabIndex, , , gMaxLengthRemark250)
   
   Call SetCtrlProperty(grdData, TabIndex)
   
   Call SetSmartTextBoxProperty(txtBuildNo, TabIndex, , , gMaxLengthDocNo)
   Call SetCtrlProperty(cmdSrhBuildNo, TabIndex)
   Call SetSmartTextBoxProperty(txtBuildName, TabIndex, True, , gMaxLengthName)
   
   Call SetSmartTextBoxProperty(txtBuildExName, TabIndex, , , gMaxLengthName)
   Call SetSmartTextBoxProperty(txtBuildExUsefulLife, TabIndex, , eNumberOnly, gMaxLengthUsefulLifeYear)
   Call SetSmartTextBoxProperty(txtBuildExPrice, TabIndex, , eCurrency)
   
   Call SetSmartTextBoxProperty(txtUnitName, TabIndex, True, , gMaxLengthName50)
   Call SetCtrlProperty(cmdSrhUnit, TabIndex)
   
   Call SetCtrlProperty(cmdAddDetail, TabIndex)
   Call SetCtrlProperty(cmdEditDetail, TabIndex)
   Call SetCtrlProperty(cmdDeleteDetail, TabIndex)
   
   Call SetCtrlProperty(cmdSaveDetail, TabIndex)
   Call SetCtrlProperty(cmdCancelDetail, TabIndex)
   
   Call SetCtrlProperty(cmdAdd, TabIndex)
   Call SetCtrlProperty(cmdEdit, TabIndex)
   Call SetCtrlProperty(cmdDelete, TabIndex)
   Call SetCtrlProperty(cmdSearch, TabIndex)
   Call SetCtrlProperty(cmdConfirm, TabIndex)

   Call SetCtrlProperty(cmdSave, TabIndex)
   Call SetCtrlProperty(cmdCancel, TabIndex)
   Call SetCtrlProperty(cmdExit, TabIndex)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCtrlProperty")
   Err.Raise gErrhandler.LastErrNo, "InitCtrlProperty", gErrhandler.LastErrMsg
End Sub

Private Function validateData() As Boolean
On Error GoTo ErrHandle
validateData = False
   
   If Trim$(txtDocExNo.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblDocExNo.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtDocExNo.Visible And txtDocExNo.Enabled Then
         txtDocExNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date(mskDocExDate.Text, lblDocExNo.Caption, True, True) Then
      mLock.UnlockUI
      If mskDocExDate.Visible And mskDocExDate.Enabled Then
         mskDocExDate.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date(mskDocExRxDate.Text, lblDocExRxDate.Caption, True, True) Then
      mLock.UnlockUI
      If mskDocExRxDate.Visible And mskDocExRxDate.Enabled Then
         mskDocExRxDate.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_Compare(mskDocExRxDate.Text, mskDocExDate.Text _
                                 , lblDocExRxDate.Caption, lblDocExDate.Caption _
                                 , DATECMP_LESSER) Then
      mLock.UnlockUI
      If mskDocExRxDate.Visible And mskDocExRxDate.Enabled Then
         mskDocExRxDate.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If cboDocExType.listindex = -1 Then
      Call GetResMsg(0, GetMsg(Require_Data_Combo, "ประเภทเอกสาร"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboDocExType.Visible And cboDocExType.Enabled Then
         cboDocExType.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If grdData.ItemCount = 0 Then
      Call GetResMsg(0, GetMsg(Require_Data_InGrid, "รายการรายละเอียดครุภัณฑ์"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cmdAddDetail.Visible And cmdAddDetail.Enabled Then
         cmdAddDetail.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
validateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function ValidateDetailData() As Boolean
On Error GoTo ErrHandle
ValidateDetailData = False

   If Trim$(txtBuildNo.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblBuildNo.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtBuildNo.Visible And txtBuildNo.Enabled Then
         txtBuildNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   Else
      If Not GetA4Building Then GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtBuildExName.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblBuildExName.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtBuildExName.Visible And txtBuildExName.Enabled Then
         txtBuildExName.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtBuildExUsefulLife.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblBuildExUsefulLife.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtBuildExUsefulLife.Visible And txtBuildExUsefulLife.Enabled Then
         txtBuildExUsefulLife.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   If Not IsNumeric(txtBuildExUsefulLife.Text) Then
      MsgBox GetMsg(Invalid_Data, "อายุการใช้งาน (ปี) ", " ข้อมูลต้องเป็นตัวเลขเท่านั้น"), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtBuildExUsefulLife.Visible And txtBuildExUsefulLife.Enabled Then
         txtBuildExUsefulLife.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   If val(txtBuildExUsefulLife.Text) = 0 Then
      MsgBox GetMsg(Invalid_Data, "อายุการใช้งาน (ปี) ", " ข้อมูลต้องมีค่ามากกว่า 0"), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtBuildExUsefulLife.Visible And txtBuildExUsefulLife.Enabled Then
         txtBuildExUsefulLife.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtBuildExPrice.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblBuildExPrice.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtBuildExPrice.Visible And txtBuildExPrice.Enabled Then
         txtBuildExPrice.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

ValidateDetailData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateDetailData")
   Err.Raise gErrhandler.LastErrNo, "ValidateDetailData", gErrhandler.LastErrMsg
End Function

Private Sub ReAssignOrderNo()
On Error GoTo ErrHandle
Dim i As String
Dim Index As Integer

   For Index = 1 To mCArray.ItemCount
      mCArray(Index, GCOL.C_ORDER) = Index
   Next Index

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ReAssignOrderNo")
   Err.Raise gErrhandler.LastErrNo, "ReAssignOrderNo", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode(ScrMode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case ScrMode
      Case initial
         Call SetEnabledTextBox(txtDocExNo, True)
         cmdSrhDocEx.Enabled = cBoolTag(cmdSrhDocEx.tag)
         
         mskDocExDate.Enabled = False
         mskDocExRxDate.Enabled = False
         
         cmdDocExDate.Enabled = False
         cmdDocExRxDate.Enabled = False
         
         cboDocExType.Enabled = False
         Call SetEnabledTextBox(txtRemark, False)
         
         grdData.Enabled = False
         
         cmdConfirm.Visible = False
         cmdCancelConfirm.Visible = False
      Case Ready
         Call SetEnabledTextBox(txtDocExNo, True)
         cmdSrhDocEx.Enabled = cBoolTag(cmdSearch.tag)
         
         mskDocExDate.Enabled = False
         mskDocExRxDate.Enabled = False
         
         cmdDocExDate.Enabled = False
         cmdDocExRxDate.Enabled = False
         
         cboDocExType.Enabled = False
         Call SetEnabledTextBox(txtRemark, False)
         
         grdData.Enabled = True
         
         If (mDocExStatus = "C") Then
            cmdConfirm.Enabled = False
            cmdConfirm.Visible = False
            cmdEdit.Enabled = False
            cmdDelete.Enabled = False
            cmdCancelConfirm.Visible = True
            cmdCancelConfirm.Enabled = cBoolTag(cmdCancelConfirm.tag)
         Else
            cmdConfirm.Visible = True
            cmdConfirm.Enabled = cBoolTag(cmdConfirm.tag)
            cmdCancelConfirm.Visible = False
            cmdCancelConfirm.Enabled = False
            cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
            cmdDelete.Enabled = cBoolTag(cmdEdit.tag)
         End If
         
         mLock.UnlockUI
         If txtDocExNo.Visible And txtDocExNo.Enabled Then
            txtDocExNo.SetFocus
         End If
         
      Case Add
         Call SetEnabledTextBox(txtDocExNo, True)
         cmdSrhDocEx.Enabled = False
         
         mskDocExDate.Enabled = True
         mskDocExRxDate.Enabled = True
         
         cmdDocExDate.Enabled = True
         cmdDocExRxDate.Enabled = True
         
         cboDocExType.Enabled = True
         Call SetEnabledTextBox(txtRemark, True)
         
         grdData.Enabled = True
         cmdConfirm.Visible = False
         cmdCancelConfirm.Visible = False
      Case Edit
         Call SetEnabledTextBox(txtDocExNo, True)
         cmdSrhDocEx.Enabled = False
         
         mskDocExDate.Enabled = True
         mskDocExRxDate.Enabled = True
         
         cmdDocExDate.Enabled = True
         cmdDocExRxDate.Enabled = True
         
         cboDocExType.Enabled = True
         Call SetEnabledTextBox(txtRemark, True)
         
         grdData.Enabled = True
         cmdConfirm.Visible = False
         cmdCancelConfirm.Visible = False
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub SetDetailMode(ScrMode As Enum_ScrMode)
On Error GoTo ErrHandle
Dim ShowEditDeleteButton As Boolean

   Select Case ScrMode
      Case initial
         
         Call SetEnabledTextBox(txtBuildNo, False)
         Call SetEnabledTextBox(txtBuildExName, False)
         Call SetEnabledTextBox(txtBuildExUsefulLife, False)
         Call SetEnabledTextBox(txtBuildExPrice, False)
         
         cmdSrhBuildNo.Enabled = False
         cmdSrhUnit.Enabled = False
         
         If MainMode = Add Or MainMode = Edit Then
            'cmdSrhBuildNo.enabled = True
            cmdAddDetail.Enabled = True
         Else
            'cmdSrhBuildNo.enabled = False
            cmdAddDetail.Enabled = False
         End If
         
         If mCArray.ItemCount > 0 Then
            ShowEditDeleteButton = True
         Else
            ShowEditDeleteButton = False
         End If
         
         cmdEditDetail.Visible = ShowEditDeleteButton: cmdEditDetail.Enabled = False
         cmdDeleteDetail.Visible = ShowEditDeleteButton: cmdDeleteDetail.Enabled = False
         
         cmdSaveDetail.Visible = False: cmdSaveDetail.Enabled = False
         cmdCancelDetail.Visible = False: cmdCancelDetail.Enabled = False
      Case Ready
         
         Call SetEnabledTextBox(txtBuildNo, True)
         Call SetEnabledTextBox(txtBuildExName, True)
         Call SetEnabledTextBox(txtBuildExUsefulLife, True)
         Call SetEnabledTextBox(txtBuildExPrice, True)
         
         cmdSrhBuildNo.Enabled = True
         cmdSrhUnit.Enabled = True
         
         cmdAddDetail.Enabled = True
         
         If mCArray.ItemCount > 0 Then
            cmdEditDetail.Visible = True: cmdEditDetail.Enabled = True
            cmdDeleteDetail.Visible = True: cmdDeleteDetail.Enabled = True
         Else
            cmdEditDetail.Visible = False: cmdEdit.Enabled = False
            cmdDeleteDetail.Visible = False: cmdDeleteDetail.Enabled = False
         End If
         
         cmdSaveDetail.Visible = False: cmdSaveDetail.Enabled = False
         cmdCancelDetail.Visible = False: cmdCancelDetail.Enabled = False
         
         grdData.Enabled = True
         
      Case Add
         Call SetEnabledTextBox(txtBuildNo, True)
         Call SetEnabledTextBox(txtBuildExName, True)
         Call SetEnabledTextBox(txtBuildExUsefulLife, True)
         Call SetEnabledTextBox(txtBuildExPrice, True)
         
         cmdSrhBuildNo.Enabled = True
         cmdSrhUnit.Enabled = True

         cmdAddDetail.Enabled = False
         cmdEditDetail.Visible = False: cmdEditDetail.Enabled = False
         cmdDeleteDetail.Visible = False: cmdDeleteDetail.Enabled = False
         
         cmdSaveDetail.Visible = True: cmdSaveDetail.Enabled = True
         cmdCancelDetail.Visible = True: cmdCancelDetail.Enabled = True
         
         grdData.Enabled = False
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetDetailMode")
   Err.Raise gErrhandler.LastErrNo, "SetDetailMode", gErrhandler.LastErrMsg
End Sub

Private Function FillDetailData() As Boolean
On Error GoTo ErrHandle
Dim BuildingName As String
Dim UnitName As String
Dim listindex As Integer

   If grdData.row = 0 Then GoTo BEFORE_EXIT
   
   txtBuildNo.Text = mCArray(grdData.row, GCOL.C_BUILD_NO)
   txtBuildNo.tag = mCArray(grdData.row, GCOL.C_BUILD_ID)
   txtBuildName.Text = mCArray(grdData.row, GCOL.C_BUILD_NAME)
   
   txtBuildExName.Text = mCArray(grdData.row, GCOL.C_BUILD_EX_NAME)
   
   txtBuildExUsefulLife.Text = mCArray(grdData.row, GCOL.C_BUILD_EX_USEFUL_LIFE)
   txtBuildExPrice.Text = mCArray(grdData.row, GCOL.C_PRICE)
   
   UnitName = mCArray(grdData.row, GCOL.C_UNIT_NAME)

   txtUnitName.Text = IIf(UnitName = "", CONST_BUILDING_UNIT_NAME, UnitName)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillDetailData")
   Err.Raise gErrhandler.LastErrNo, "FillDetailData", gErrhandler.LastErrMsg
End Function

Private Function DoSearchJob() As Boolean
On Error GoTo ErrHandle
Dim frm As frmACCS403s
Set frm = New frmACCS403s

   frm.show vbModal
   
   If frm.P_SELECTED Then
   
      MainMode = initial
      DetailMode = initial
      
      Call SetMode(Me, MainMode)
      Call SetLocalMode(MainMode)
      Call SetDetailMode(DetailMode)
   
      Call ClearGrid
      Call ClearField
      Call ClearDetailField
      
      mRegBuildExDocID = frm.P_REG_DOC_ID
      mDocExNO = frm.P_REG_DOC_NO
      txtDocExNo.Text = frm.P_REG_DOC_NO
   
      If Not mRegBuildExDocID = "" Then
         If Not GetBuildExData Then GoTo BEFORE_EXIT
         Call FillDetailData
      Else
         GoTo BEFORE_EXIT
      End If
      
      MainMode = Ready
      DetailMode = initial
      
      Call SetMode(Me, MainMode)
      Call SetLocalMode(MainMode)
      Call SetDetailMode(DetailMode)
   
      mLock.UnlockUI
      txtDocExNo.SetFocus
      
   End If
   
   Unload frm

BEFORE_EXIT:
   Set frm = Nothing
   Exit Function
ErrHandle:
   Set frm = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "DoSearchJob")
   Err.Raise gErrhandler.LastErrNo, "DoSearchJob", gErrhandler.LastErrMsg
End Function

Private Sub cmdCancelConfirm_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If MsgBox("ยืนยันการยกเลิกลงทะเบียนคุมสินทรัพย์ กลุ่มอาคารสถานที่ กรณีต่อเติมอาคาร", vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If
      
   If Not CancelConfirmToDB Then GoTo BEFORE_EXIT
   If Not GetBuildExData Then GoTo BEFORE_EXIT
   
   Call FillDetailData
   
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
   Call SetDetailMode(DetailMode)
   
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

Private Sub cmdDocExDate_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDocExDate)
   mLock.UnlockUI
   If mskDocExDate.Visible And mskDocExDate.Enabled Then
      mskDocExDate.SetFocus
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDocExDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDocExRxDate_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDocExRxDate)
   mLock.UnlockUI
   If mskDocExRxDate.Visible And mskDocExRxDate.Enabled Then
      mskDocExRxDate.SetFocus
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDocExRxDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'##################################################################
'#                                                                #
'#                      CONTROL EVENT ZONE                        #
'#                                                                #
'##################################################################

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not DoSearchJob Then GoTo BEFORE_EXIT

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdView2_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSrhBuildNo_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim frm As frmACCS407_1
Set frm = New frmACCS407_1

   frm.show vbModal
   
   If frm.P_SELECTED Then
      txtBuildNo.Text = frm.P_BUILD_NO
      txtBuildNo.tag = frm.P_BUILD_ID
      txtBuildName.Text = frm.P_BUILD_NAME
   End If

Set frm = Nothing
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSrhBuildNo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSrhDocEx_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not DoSearchJob Then GoTo BEFORE_EXIT
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSrhDocEx_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'##################################################################
'#                                                                #
'#                   DETAIL TRANSACTION ZONE                      #
'#                                                                #
'##################################################################

Private Sub cmdAddDetail_Click()
On Error GoTo ErrHandle

   Call ClearDetailField

   DetailMode = Add
   Call SetDetailMode(DetailMode)
   
   txtUnitName.Text = CONST_BUILDING_UNIT_NAME
   
   txtBuildNo.SetFocus
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAddDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancelDetail_Click()
On Error GoTo ErrHandle

   If mCArray.ItemCount > 0 Then
      DetailMode = Ready
      grdData.row = 1
      Call FillDetailData
   Else
      DetailMode = initial
      Call ClearDetailField
   End If
   
   Call SetDetailMode(DetailMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDeleteDetail_Click()
On Error GoTo ErrHandle

   If Not DeleteToGrid Then GoTo BEFORE_EXIT

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDeleteDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEditDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not ValidateDetailData Then GoTo BEFORE_EXIT
   If Not UpdateToGrid Then GoTo BEFORE_EXIT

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

Private Sub cmdSaveDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not ValidateDetailData Then GoTo BEFORE_EXIT
   If Not InsertToGrid Then GoTo BEFORE_EXIT
   
   Call ClearDetailField
   mLock.UnlockUI
   
   txtUnitName.Text = CONST_BUILDING_UNIT_NAME
   txtBuildNo.SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSaveDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle

   If mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   
   mCArray.Clear
   mCGridEX.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ClearDetailField()
On Error GoTo ErrHandle

   txtBuildNo.Text = ""
   txtBuildNo.tag = "" 'For BuildID
   txtBuildName.Text = ""
   
   txtBuildExName.Text = ""
   txtBuildExUsefulLife.Text = ""
   txtBuildExPrice.Text = ""
   txtUnitName.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearDetailField")
   Err.Raise gErrhandler.LastErrNo, "ClearDetailField", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField(Optional ClearByDocNo As Boolean)
On Error GoTo ErrHandle

   mDocExNO = ""
   mRegBuildExDocID = ""
   mOrgID = ""
   mDocExStatus = ""
   mDocExType = ""

   If Not ClearByDocNo Then
      txtDocExNo.Text = ""
   End If
   
   mskDocExDate.Text = gConstMskDate
   mskDocExRxDate.Text = gConstMskDate
   
   cboDocExType.listindex = -1
   
   txtRemark.Text = ""
   
   txtCreateUser.Text = ""
   txtCreateDate.Text = ""
   
   txtUpdateUser.Text = ""
   txtUpdateDate.Text = ""
   
   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub cmdSrhUnit_Click()
On Error GoTo ErrHandle
Dim frm As frmUnit
Set frm = New frmUnit

   frm.show vbModal
   
   If frm.Choose Then
      txtUnitName.Text = frm.UnitName
   End If

Set frm = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSrhUnit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_SelectionChange()
On Error GoTo ErrHandle

   Call FillDetailData

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_SelectionChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDocExDate_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDocExDate)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDocExDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDocExRxDate_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDocExRxDate)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDocExRxDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBuildNo_Change()
On Error GoTo ErrHandle

   txtBuildNo.tag = ""
   txtBuildName.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBuildNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBuildNo_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not KeyAscii = 13 Then GoTo BEFORE_EXIT
   If Trim$(txtBuildNo.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblBuildNo.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtBuildNo.Visible And txtBuildNo.Enabled Then
         txtBuildNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If Not GetA4Building Then
      txtBuildNo.Text = ""
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtBuildNo_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocExNo_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not (MainMode = Ready Or MainMode = initial) Then GoTo BEFORE_EXIT
   
   Call ClearField(True)
   Call ClearDetailField
   
   MainMode = initial
   DetailMode = initial
   
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
   Call SetDetailMode(DetailMode)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtDocExNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocExNo_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not KeyAscii = 13 Then GoTo BEFORE_EXIT
   If Not CheckKeyPress_Permission(cmdSearch.tag, 13) Then GoTo BEFORE_EXIT
   If txtDocExNo.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblDocExNo.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtDocExNo.Visible And txtDocExNo.Enabled Then
         txtDocExNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   If MainMode = Add Or MainMode = Edit Then GoTo BEFORE_EXIT
   
   'If Not GetRegDocExID Then GoTo BEFORE_EXIT
   If Not GetBuildExData Then
      mLock.UnlockUI
      If txtDocExNo.Visible And txtDocExNo.Enabled Then
         txtDocExNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   Call FillDetailData
   
   MainMode = Ready
   DetailMode = initial
   
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
   Call SetDetailMode(DetailMode)
   
   mLock.UnlockUI
   txtDocExNo.SetFocus
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtDocExNo_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'##################################################################
'#                                                                #
'#                    FORM TRANSACTION ZONE                       #
'#                                                                #
'##################################################################

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle

   Call ClearField
   Call ClearDetailField

   MainMode = Add
   DetailMode = initial
   
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
   Call SetDetailMode(DetailMode)
   
   txtDocExNo.SetFocus

BEFORE_EXIT:
   Exit Sub
ErrHandle:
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
   
   If MainMode = Add Then
      MainMode = initial
      DetailMode = initial
      
      Call ClearField
      Call ClearDetailField
      
   ElseIf MainMode = Edit Then
      If Not GetBuildExData Then GoTo BEFORE_EXIT
      Call FillDetailData
      
      MainMode = Ready
      DetailMode = initial
      
   End If
   
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
   Call SetDetailMode(DetailMode)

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

Private Sub cmdConfirm_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If MsgBox(("ต้องการ ยืนยัน" & "ข้อมูล" & TITLE_NAME & "หรือไม่"), _
      vbYesNo + vbQuestion + vbDefaultButton2, _
      MSG_TITLE_QUESTION) = vbNo _
      Then GoTo BEFORE_EXIT

   If Not ConfirmToDB Then GoTo BEFORE_EXIT
   If Not GetBuildExData Then GoTo BEFORE_EXIT
   
   Call FillDetailData
   
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
   Call SetDetailMode(DetailMode)
   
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

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If MsgBox(GetMsg(Delete_Data_Confirm, TITLE_NAME), _
      vbYesNo + vbQuestion + vbDefaultButton2, _
      MSG_TITLE_QUESTION) = vbNo _
      Then GoTo BEFORE_EXIT
      
   If Not DeleteToDB Then GoTo BEFORE_EXIT

   Call ClearField
   Call ClearDetailField

   MainMode = initial
   DetailMode = initial
   
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
   Call SetDetailMode(DetailMode)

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

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle

   MainMode = Edit
   DetailMode = Ready
   
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
   Call SetDetailMode(DetailMode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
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

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not validateData Then GoTo BEFORE_EXIT
   
   If MainMode = Add Then
      If Not InsertToDB Then GoTo BEFORE_EXIT
   ElseIf MainMode = Edit Then
      If Not UpdateToDB Then GoTo BEFORE_EXIT
   End If
   
   If Not GetBuildExData Then GoTo BEFORE_EXIT
   
   Call FillDetailData
   
   MainMode = Ready
   DetailMode = initial
   
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
   Call SetDetailMode(DetailMode)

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

'##################################################################
'#                                                                #
'#                       FORM EVENT ZONE                          #
'#                                                                #
'##################################################################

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
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   
   Me.tag = SCREEN_ID
   
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   
   cmdConfirm.tag = "APPROVE"
   
   cmdSrhDocEx.tag = "SEARCH"
   
   Call InitForm_Style(Me, True, True)
   Call InitGrid
   Call InitCtrlProperty
   Call LoadDataComboBox
   
   Call ClearField
   Call ClearDetailField
   
   MainMode = initial
   DetailMode = initial
   
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
   Call SetDetailMode(DetailMode)
   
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

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   
   Set frmACCS403 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function CancelConfirmToDB() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim sServiceName As String

   CancelConfirmToDB = False

   sServiceName = "A4_CancelRegAssetDoc"
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", SERVICE_OPTION) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REG_ASSET_DOC_ID", mRegBuildExDocID) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, edit_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT

   CancelConfirmToDB = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "CancelConfirmToDB")
   Err.Raise gErrhandler.LastErrNo, "CancelConfirmToDB", gErrhandler.LastErrMsg
End Function
