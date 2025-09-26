VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS522 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7515
   ClientLeft      =   195
   ClientTop       =   2010
   ClientWidth     =   11820
   LinkTopic       =   "Form3"
   LockControls    =   -1  'True
   ScaleHeight     =   7515
   ScaleWidth      =   11820
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   1995
      Left            =   0
      TabIndex        =   23
      Top             =   4080
      Width           =   11655
      Begin VB.OptionButton optMultiply 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ต่อเติมอุปกรณ์"
         Height          =   255
         Left            =   4080
         TabIndex        =   8
         Top             =   350
         Width           =   1335
      End
      Begin VB.OptionButton optOverHaul 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ปรับปรุงสภาพ"
         Height          =   255
         Left            =   2430
         TabIndex        =   7
         Top             =   350
         Width           =   1335
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   3585
         Style           =   1  'Graphical
         TabIndex        =   10
         TabStop         =   0   'False
         Top             =   730
         Width           =   315
      End
      Begin EMS.SmartTextBox txtRemark 
         Height          =   315
         Left            =   2400
         TabIndex        =   13
         Top             =   1210
         Width           =   8235
         _ExtentX        =   14526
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
      Begin EMS.SmartTextBox txtIncreaseAge 
         Height          =   315
         Left            =   9540
         TabIndex        =   12
         Top             =   730
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   99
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   0
         Left            =   2430
         TabIndex        =   9
         Tag             =   "UsableDate"
         Top             =   730
         Width           =   1125
         _ExtentX        =   1984
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtCost 
         Height          =   315
         Left            =   5130
         TabIndex        =   11
         Top             =   730
         Width           =   1485
         _ExtentX        =   2619
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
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
      Begin VB.Label lblIncreaseAgeMonths 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "กำหนดอายุการใช้งาน (เดือน)"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   7430
         TabIndex        =   41
         Top             =   790
         Visible         =   0   'False
         Width           =   2040
      End
      Begin VB.Label lblUsableDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่พร้อมใช้งาน/พร้อมโอน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   420
         TabIndex        =   27
         Top             =   790
         Width           =   1950
      End
      Begin VB.Label lblIncreaseAge 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "กำหนดอายุการใช้งานมาตรฐานใหม่ (ปี)"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   6750
         TabIndex        =   26
         Top             =   790
         Width           =   2715
      End
      Begin VB.Label lblRemark 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเหตุ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1545
         TabIndex        =   25
         Top             =   1270
         Width           =   675
      End
      Begin VB.Label lblCost 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "มูลค่าสินทรัพย์"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   4050
         TabIndex        =   24
         Top             =   790
         Width           =   1005
      End
   End
   Begin VB.CommandButton cmdConfirm 
      Caption         =   "ยืนยันปรับปรุงสินทรัพย์"
      Height          =   300
      Left            =   4800
      TabIndex        =   18
      Top             =   6720
      Width           =   1935
   End
   Begin VB.CommandButton cmdDoc 
      Caption         =   "เลือกเครื่องจักรกล"
      Height          =   300
      Left            =   7770
      TabIndex        =   19
      Top             =   6720
      Width           =   1500
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   300
      Left            =   120
      TabIndex        =   14
      Top             =   6720
      Width           =   1100
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   300
      Left            =   1290
      TabIndex        =   15
      Top             =   6720
      Width           =   1100
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   300
      Left            =   2460
      TabIndex        =   16
      Top             =   6720
      Width           =   1100
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   300
      Left            =   9345
      TabIndex        =   20
      Top             =   6720
      Width           =   1100
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   300
      Left            =   3615
      TabIndex        =   17
      Top             =   6720
      Width           =   1100
   End
   Begin EMS.SmartTextBox txtDateModify 
      Height          =   315
      Left            =   9840
      TabIndex        =   33
      TabStop         =   0   'False
      Top             =   6240
      Width           =   1800
      _ExtentX        =   3175
      _ExtentY        =   556
      Alignment       =   2
      BackColor       =   14737632
      BorderStyle     =   0
      BorderColor     =   14737632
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
   Begin EMS.SmartTextBox txtUserModify 
      Height          =   315
      Left            =   6345
      TabIndex        =   34
      TabStop         =   0   'False
      Top             =   6240
      Width           =   2205
      _ExtentX        =   3889
      _ExtentY        =   556
      BackColor       =   14737632
      BorderStyle     =   0
      BorderColor     =   14737632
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
   Begin EMS.SmartTextBox txtDateCreate 
      Height          =   315
      Left            =   3705
      TabIndex        =   35
      TabStop         =   0   'False
      Top             =   6240
      Width           =   1800
      _ExtentX        =   3175
      _ExtentY        =   556
      Alignment       =   2
      BackColor       =   14737632
      BorderStyle     =   0
      BorderColor     =   14737632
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
   Begin EMS.SmartTextBox txtUserCreate 
      Height          =   315
      Left            =   645
      TabIndex        =   36
      TabStop         =   0   'False
      Top             =   6240
      Width           =   2205
      _ExtentX        =   3889
      _ExtentY        =   556
      BackColor       =   14737632
      BorderStyle     =   0
      BorderColor     =   14737632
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
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ข้อมูลเครื่องจักรกล"
      Height          =   4095
      Left            =   0
      TabIndex        =   28
      Top             =   0
      Width           =   11655
      Begin GridEX20.GridEX grdData 
         Height          =   3420
         Left            =   6090
         TabIndex        =   6
         Top             =   420
         Width           =   5415
         _ExtentX        =   9551
         _ExtentY        =   6033
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         HideSelection   =   2
         HeaderStyle     =   3
         MethodHoldFields=   -1  'True
         AllowColumnDrag =   0   'False
         AllowEdit       =   0   'False
         BorderStyle     =   2
         GroupByBoxVisible=   0   'False
         RowHeaders      =   -1  'True
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmEMSS522.frx":0000
         FormatStyle(2)  =   "frmEMSS522.frx":015C
         FormatStyle(3)  =   "frmEMSS522.frx":020C
         FormatStyle(4)  =   "frmEMSS522.frx":02C0
         FormatStyle(5)  =   "frmEMSS522.frx":0398
         FormatStyle(6)  =   "frmEMSS522.frx":0450
         FormatStyle(7)  =   "frmEMSS522.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmEMSS522.frx":0550
      End
      Begin EMS.SmartTextBox txtOrgCode 
         Height          =   315
         Index           =   0
         Left            =   1950
         TabIndex        =   3
         Top             =   1380
         Width           =   900
         _ExtentX        =   1588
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
      Begin EMS.SmartTextBox txtMachineCode 
         Height          =   315
         Left            =   1950
         TabIndex        =   1
         Top             =   900
         Width           =   1320
         _ExtentX        =   2328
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
      Begin EMS.SmartTextBox txtYear 
         Height          =   315
         Left            =   1950
         TabIndex        =   0
         Top             =   420
         Width           =   735
         _ExtentX        =   1296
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
      Begin EMS.SmartTextBox txtBrandRev 
         Height          =   315
         Left            =   1950
         TabIndex        =   5
         Top             =   1890
         Width           =   4020
         _ExtentX        =   7091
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
      Begin EMS.SmartTextBox txtOrgDesc 
         Height          =   315
         Index           =   0
         Left            =   2880
         TabIndex        =   4
         Top             =   1380
         Width           =   3090
         _ExtentX        =   5450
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
      Begin EMS.SmartTextBox txtMachineDesc 
         Height          =   315
         Left            =   3300
         TabIndex        =   2
         Top             =   900
         Width           =   2670
         _ExtentX        =   4710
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
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   4
         Left            =   1050
         TabIndex        =   32
         Top             =   480
         Width           =   870
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "ยี่ห้อ/รุ่น"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   3
         Left            =   1335
         TabIndex        =   31
         Top             =   1950
         Width           =   585
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเลขเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   2
         Left            =   360
         TabIndex        =   30
         Top             =   960
         Width           =   1560
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "ศูนย์เครื่องจักรกลต้นสังกัด"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   0
         Left            =   60
         TabIndex        =   29
         Top             =   1440
         Width           =   1860
      End
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   300
      Left            =   10530
      TabIndex        =   21
      Top             =   6720
      Width           =   1100
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   300
      Left            =   10530
      TabIndex        =   22
      Top             =   6720
      Width           =   1100
   End
   Begin VB.Label lblData 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "ผู้สร้าง"
      Height          =   195
      Index           =   9
      Left            =   120
      TabIndex        =   40
      Top             =   6300
      Width           =   435
   End
   Begin VB.Label lblData 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "วันที่สร้าง"
      Height          =   195
      Index           =   10
      Left            =   3000
      TabIndex        =   39
      Top             =   6300
      Width           =   645
   End
   Begin VB.Label lblData 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "วันที่ปรับปรุง"
      Height          =   195
      Index           =   12
      Left            =   8700
      TabIndex        =   38
      Top             =   6300
      Width           =   885
   End
   Begin VB.Label lblData 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "ผู้ปรับปรุง"
      Height          =   195
      Index           =   11
      Left            =   5595
      TabIndex        =   37
      Top             =   6300
      Width           =   675
   End
End
Attribute VB_Name = "frmEMSS522"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public mLogin As Boolean
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS522"
Private Const FORM_TITLE = "ข้อมูลเครื่องจักรกลจากการซ่อมปรับปรุงสภาพ"
Private Const SCREEN_ID = "EMSS522"
Private Const PROJECT_RET_DELETE_FAIL = "6"
Private mSCREEN_NO As String
Private mOVERHAUL_ID As String
Private mDOH_ID As String
Private mOrg_ID As String
Private mBUDGET_YEAR As String
Private mStatus As String
Private mCGridEx As CGridEX
Private mCArray As CGrdArray
Private Type TypeMode
   Mode As Enum_ScrMode
End Type

Private mScreenMasterMode As TypeMode
Private Enum COL_GRID
DOC_DATE = 0
DOC_NO
SUM_EXPENSE
REPAIR_ORG_NAME
CLOSE_DATE
REPAIR_ORG_FULLCODE
REPAIR_REQ_ID
COL_COUNT
End Enum
'###############################################
'##                                          Form Event                                                  ##
'###############################################

Private mBlnFormLoad As Boolean

Private Function initGrid() As Boolean
   On Error GoTo ErrHandle
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   Set mCGridEx = New CGridEX
   Set mCArray = New CGrdArray

   Call Grid_Init_Default(grdData, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ พ.6-01", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ พ.6-01", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รวมค่าซ่อม", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกลที่ซ่อม", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ปิดงานซ่อม", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "REPAIR_ORG_FULLCODE", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "REPAIR_REQ_ID", 0, jgexAlignCenter, jgexNoButton, , False)
   m_TotalWidth = 8
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 400)
   Call mCArray.init(COL_GRID.COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   grdData.AllowEdit = False
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initGrid")
   err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function Delete_ToDB() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim mServiceName As String
Dim lngRetCode As Long
Dim strRetMsg As String
Delete_ToDB = False
pSASD = gSASc.SASDAlloc
If Not modUtil.SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSASc, pSASD, "OVERHAUL_ID", mOVERHAUL_ID) Then GoTo BEFORE_EXIT
mServiceName = "E5_DelOverhaul"
If Not modUtil.CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT

If rcode <= 0 Then
   Call GetResMsg(0, GetMsg(Delete_Data_Fail), mServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If
sData = gSASc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_INVALID_PRECONDITION Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(0, GetMsg(Delete_Data_Fail, ""), sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
ElseIf val(sData) = RET_INVALID_DATABASE Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(0, GetMsg(Delete_Data_Fail, ""), sData, vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
ElseIf Trim(sData) = PROJECT_RET_DELETE_FAIL Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG_TH")
   Call GetResMsg(0, GetMsg(Delete_Data_Fail, sData), "", vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(0, GetMsg(Delete_Data_Fail), sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If
Delete_ToDB = True
BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Delete_ToDB")
   err.Raise gErrhandler.LastErrNo, "Delete_ToDB", gErrhandler.LastErrMsg
End Function

Private Sub cmdConfirm_Click()
   On Error GoTo ErrHandle
   Dim blnNotEditData As Boolean
   Dim sDocNo As String
   Dim errcode As Long
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If MsgBox("ต้องการยืนยันปรับปรุงสินทรัพย์ หรือไม่?", vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   If Not ConfirmToDB("C", "ไม่สามารถยืนยันปรับปรุงสินทรัพย์ได้") Then GoTo BEFORE_EXIT
   Call mCArray.Clear
   Call mCGridEx.Rebind
   If LoadData Then
      Call Chk_Enable_Master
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
Private Function ConfirmToDB(ByVal sServiceOpt As String, ByVal sMsg As String) As Boolean
   On Error GoTo ErrHandle
   Dim pInSASD As Long
   Dim pOutSASD As Long
   Dim mServiceName As String
   Dim s As String
   Dim z As String
   Dim r As Long
   pInSASD = gSASc.SASDAlloc
   If Not modUtil.SASDClear(gSASc, pInSASD) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, pInSASD, "OVERHAUL_ID", mOVERHAUL_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSASc, pInSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   mServiceName = "E5_ConfOverhaul"
   If Not modUtil.CallService(gSASc, mServiceName, pInSASD, pOutSASD, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If pOutSASD <= 0 Then
      Call GetResMsg(ERR_CODE_LOAD_FAIL, sMsg, mServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
      Call EndProgram
      GoTo BEFORE_EXIT
   End If
   
   
   s = gSASc.SASDGetValue(pOutSASD, RET_CODE)
   r = val(s)
   If r >= RET_INVALID_NOT_NULL Then
      s = gSASc.SASDGetValue(pOutSASD, "RET_MSG")
      z = gSASc.SASDGetValue(pOutSASD, "RET_MSG_TH")
      If Len(z) > 0 Then
         gDetail = s
         MsgBox z, vbExclamation
         GoTo BEFORE_EXIT
      End If
      Call GetResMsg(0, sMsg, s, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
   
   ConfirmToDB = True
BEFORE_EXIT:
   Call CallSASDFree(gSASc, pInSASD, pOutSASD)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pInSASD, pOutSASD)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If MsgBox(GetMsg(Delete_Data_Confirm, " เครื่องจักรกลจากการซ่อมปรับปรุงสภาพ"), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   If Not Delete_ToDB Then GoTo BEFORE_EXIT
   mScreenMasterMode.Mode = Initial
   Call bSetUI(mScreenMasterMode.Mode)
   mOVERHAUL_ID = ""
   Call mCArray.Clear
   Call mCGridEx.DataClear
   Call mCGridEx.Rebind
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
   If Not mLock.LockUI Then
      Exit Sub
   End If
   mScreenMasterMode.Mode = Edit
   Call bSetUI(mScreenMasterMode.Mode)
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

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.cStatusBar1.FormNo = mSCREEN_NO
   frmMain.lblScreenName.Caption = FORM_TITLE
   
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

   Dim i As Integer
   Set mCGridEx = New CGridEX
   Set mCArray = New CGrdArray
   
   mSCREEN_NO = SCREEN_ID
   Me.tag = mSCREEN_NO
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdConfirm.tag = "CONFIRM"
   cmdDoc.tag = "FINDDOC"
   Call initGrid
   cmdDoc.Visible = False
   cmdSave.Visible = False
   cmdCancel.Visible = False
   cmdConfirm.Visible = True
   
   mScreenMasterMode.Mode = Initial
   '!!! Must Call ControlPermission Before InitForm_Stype !!!
'   Call ControlPermission
   Call InitForm_Style(Me, True, True)
   Call bSetUI(mScreenMasterMode.Mode)
   Call SwitchDisplayOverhaul(True)
   
   For i = 0 To cmdDate.count - 1
        cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
   Next i

   Set mLock = New clsLockUI
   Call mLock.init(Me)
   
'   '### hardcode ###
'   txtOrgCode(0).Text = "410-00"
'   txtOrgDesc(0).Text = "สำนักทางหลวงที่ 11(กรุงเทพ)"
'   txtOrgCode(1).Text = "240-00"
'   txtOrgDesc(1).Text = "สำนักเครื่องกลและสื่อสาร"
'   txtMachineCode.Text = "44-6564-89-1"
'   txtMachineDesc.Text = "รถบรรทุกปิคอัพเล็ก กระบะบรรทุก"
'   txtBrandRev.Text = "TOYOTA/LN56R-MR"
'   txtYear.Text = "2552"
'   mskDate(0).Text = "20/12/2552"
'   mskDate(1).Text = "24/12/2552"
'   txtValue.Text = "22,500.00"
'   txtAge.Text = "6"
'   txtRemark.Text = ""
'   txt601.Text = "240/250/001/001"
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set frmEMSS522 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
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
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   mScreenMasterMode.Mode = Add
   Call bSetUI(mScreenMasterMode.Mode)
   Call SwitchDisplayOverhaul(True)
   mCArray.Clear
   mCGridEx.Rebind
   cmdExit.Visible = False
   cmdConfirm.Visible = False
   cmdDoc.Visible = True
   cmdSave.Visible = True
   cmdCancel.Visible = True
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
   Dim sBefChange As String
   If mScreenMasterMode.Mode = Edit Then
      sBefChange = "EDIT"
   Else
      sBefChange = ""
   End If
   
   Call ClearData
   mScreenMasterMode.Mode = Initial
   Call bSetUI(Initial)
   
   If sBefChange = "EDIT" Then
      If LoadData Then
         Call Chk_Enable_Master
      End If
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

   Call ClickCalendar(mskDate(Index))
   
   Me.Enabled = True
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

Private Sub cmdDoc_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm As frmEMSS522_1
   Set frm = New frmEMSS522_1
   Load frm
   frm.show vbModal
   If Not frm.gCancel Then
      mDOH_ID = Trim(frm.gDOH_ID)
      mBUDGET_YEAR = Trim(frm.gBUDGET_YEAR)
      If Not GetEquipForOverHaul Then
         Unload frm
         GoTo BEFORE_EXIT
      End If
   End If
   Unload frm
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

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Me.Hide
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

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If Not Validate_Master Then GoTo BEFORE_EXIT
   If mScreenMasterMode.Mode = Add Then
      If Not Insert_ToDB Then GoTo BEFORE_EXIT
   Else
      If Not Update_ToDB Then GoTo BEFORE_EXIT
   End If
   
   mScreenMasterMode.Mode = Initial
   Call bSetUI(mScreenMasterMode.Mode)
   Call mCArray.Clear
   Call mCGridEx.DataClear
   Call mCGridEx.Rebind
   If Not LoadData Then
   End If
   Call Chk_Enable_Master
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

Private Function Validate_Master() As Boolean
   On Error GoTo ErrHandle
   Validate_Master = False
   
   Dim sMsgErr As String
   
   If Trim$(txtYear.Text) = "" Then
      Call GetResMsg(0, "กรุณาเลือกเครื่องจักรกล", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cmdDoc.Enabled Then cmdDoc.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(0).Text, True, , "วันที่พร้อมใช้งาน/พร้อมโอน", , False) Then
      mLock.UnlockUI
      If mskDate(0).Enabled Then mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtCost.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "มูลค่าสินทรัพย์"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtCost.Enabled Then txtCost.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If val(txtCost.Text) <= 0 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "มูลค่าสินทรัพย์ ต้องมากกว่า 0 "), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtCost.Enabled Then txtCost.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtIncreaseAge.Text) = "" Then
      If optOverHaul.value = True Then
         sMsgErr = lblIncreaseAge.Caption
      Else
         sMsgErr = lblIncreaseAgeMonths.Caption
      End If
      Call GetResMsg(0, GetMsg(Missing_Data, sMsgErr), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtIncreaseAge.Enabled Then txtIncreaseAge.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If val(txtIncreaseAge.Text) <= 0 Then
      If optOverHaul.value = True Then
         sMsgErr = lblIncreaseAge.Caption
      Else
         sMsgErr = lblIncreaseAgeMonths.Caption
      End If
      Call GetResMsg(0, sMsgErr & " ต้องมากกว่า 0", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtIncreaseAge.Enabled Then txtIncreaseAge.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   Validate_Master = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Master")
   err.Raise gErrhandler.LastErrNo, "Validate_Master", gErrhandler.LastErrMsg
End Function
Private Function Insert_ToDB() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim sDataThai As String
Dim ORG_ID As String
Dim BUDGET_YEAR As String
Dim DOH_ID As String
Dim USABLE_DATE As String
Dim COST As String
Dim INCREASE_AGE As String
Dim OVERHAUL_FLAG As String
Dim REMARK As String
Dim USER_NAME As String
Dim RECORD_COUNT As String
Dim REPAIR_REQ_ID As String
Dim i As Long, lngRowCount As Long
Dim mServiceName As String
Dim sMsgThai As String
Insert_ToDB = False

mOrg_ID = gUser.ORG_ID
ORG_ID = mOrg_ID
BUDGET_YEAR = Trim$(txtYear.Text)
DOH_ID = mDOH_ID
USABLE_DATE = DateDMY2YMD(Trim$(mskDate(0).Text))
COST = Replace(Trim(txtCost.Text), ",", "")
INCREASE_AGE = Replace(Trim(txtIncreaseAge.Text), ",", "")
If optOverHaul.value = True Then
   OVERHAUL_FLAG = "Y"
ElseIf optMultiply.value = True Then
   OVERHAUL_FLAG = "N"
Else
   OVERHAUL_FLAG = "Y"
End If
REMARK = txtRemark.Text
USER_NAME = gUser.UserName

pSASD = gSASc.SASDAlloc
If Not modUtil.SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSASc, pSASD, "ORG_ID", mOrg_ID) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", BUDGET_YEAR) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSASc, pSASD, "DOH_ID", DOH_ID) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSASc, pSASD, "USABLE_DATE", USABLE_DATE) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSASc, pSASD, "COST", COST) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSASc, pSASD, "INCREASE_AGE", INCREASE_AGE) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSASc, pSASD, "OVERHAUL_FLAG", OVERHAUL_FLAG) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSASc, pSASD, "REMARK", REMARK) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSASc, pSASD, "USER_NAME", USER_NAME) Then GoTo BEFORE_EXIT
lngRowCount = 0
For i = 1 To mCArray.ItemCount
      REPAIR_REQ_ID = Trim$(mCArray.data(i, COL_GRID.REPAIR_REQ_ID))
      If Not modUtil.SASDAddVar_Array(gSASc, pSASD, "REPAIR_REQ_ID", REPAIR_REQ_ID, lngRowCount) Then GoTo BEFORE_EXIT
      lngRowCount = lngRowCount + 1
Next
If Not modUtil.SASDAddVar(gSASc, pSASD, "ROW_COUNT", CStr(lngRowCount)) Then GoTo BEFORE_EXIT
mServiceName = "E5_InsOverhaul"
If Not modUtil.CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
If rcode <= 0 Then
   Call GetResMsg(0, GetMsg(Add_Data_Fail), mServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSASc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DUPLICATE_DATA Then
   sDataThai = gSASc.SASDGetValue(rcode, RET_MSG_TH)
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   If Trim$(sDataThai) <> "" Then
      Call GetResMsg(0, GetMsg(Add_Data_Fail, vbNewLine & sDataThai), sData, vbCritical, MSG_TITLE_CRITICAL)
   Else
     Call GetResMsg(0, GetMsg(Add_Data_Fail, vbNewLine & "เลขที่บันทึกข้อความ จน.1 ซ้ำ"), sData, vbCritical, MSG_TITLE_CRITICAL)
   End If
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   sMsgThai = gSASc.SASDGetValue(rcode, "RET_MSG_TH")
   If Len(sMsgThai) > 0 Then
      gDetail = sData
      MsgBox sMsgThai, vbExclamation
      GoTo BEFORE_EXIT
   End If
   Call GetResMsg(0, GetMsg(Add_Data_Fail), sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

mOVERHAUL_ID = SASDGetValue(gSASc, rcode, "CUR_OVERHUAL_ID")

Insert_ToDB = True
BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Insert_ToDB")
   err.Raise gErrhandler.LastErrNo, "Insert_ToDB", gErrhandler.LastErrMsg
End Function

Private Function Update_ToDB() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim sDataThai As String
Dim OVERHAUL_ID As String
Dim USABLE_DATE As String
Dim COST As String
Dim INCREASE_AGE As String
Dim OVERHAUL_FLAG As String
Dim REMARK As String
Dim USER_NAME As String

Dim i As Long, lngRowCount As Long
Dim mServiceName As String
Dim sMsgThai As String
Update_ToDB = False
OVERHAUL_ID = mOVERHAUL_ID
USABLE_DATE = DateDMY2YMD(Trim$(mskDate(0).Text))
COST = Replace(Trim(txtCost.Text), ",", "")
INCREASE_AGE = Replace(Trim(txtIncreaseAge.Text), ",", "")
If optOverHaul.value = True Then
   OVERHAUL_FLAG = "Y"
ElseIf optMultiply.value = True Then
   OVERHAUL_FLAG = "N"
Else
   OVERHAUL_FLAG = "Y"
End If
REMARK = txtRemark.Text
USER_NAME = gUser.UserName
pSASD = gSASc.SASDAlloc

If Not modUtil.SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSASc, pSASD, "OVERHAUL_ID", OVERHAUL_ID) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSASc, pSASD, "USABLE_DATE", USABLE_DATE) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSASc, pSASD, "COST", COST) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSASc, pSASD, "INCREASE_AGE", INCREASE_AGE) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSASc, pSASD, "OVERHAUL_FLAG", OVERHAUL_FLAG) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSASc, pSASD, "REMARK", REMARK) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSASc, pSASD, "USER_NAME", USER_NAME) Then GoTo BEFORE_EXIT

mServiceName = "E5_UpdOverhaul"
If Not modUtil.CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
If rcode <= 0 Then
   Call GetResMsg(0, GetMsg(Add_Data_Fail), mServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If
sData = gSASc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DUPLICATE_DATA Then
   sDataThai = gSASc.SASDGetValue(rcode, RET_MSG_TH)
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   If Trim$(sDataThai) <> "" Then
      Call GetResMsg(0, GetMsg(Add_Data_Fail, vbNewLine & sDataThai), sData, vbCritical, MSG_TITLE_CRITICAL)
   Else
     Call GetResMsg(0, GetMsg(Add_Data_Fail, vbNewLine & "เลขที่บันทึกข้อความ จน.1 ซ้ำ"), sData, vbCritical, MSG_TITLE_CRITICAL)
   End If
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   sMsgThai = gSASc.SASDGetValue(rcode, "RET_MSG_TH")
   If Len(sMsgThai) > 0 Then
      gDetail = sData
      MsgBox sMsgThai, vbExclamation
      GoTo BEFORE_EXIT
   End If
   Call GetResMsg(0, GetMsg(Add_Data_Fail), sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

Update_ToDB = True
BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Insert_ToDB")
   err.Raise gErrhandler.LastErrNo, "Insert_ToDB", gErrhandler.LastErrMsg
End Function

Private Sub ClearData()
On Error GoTo ErrHandle
   txtYear.Text = ""
   txtMachineCode.Text = ""
   txtMachineDesc.Text = ""
   txtOrgCode(0).Text = ""
   txtOrgDesc(0).Text = ""
   txtBrandRev.Text = ""
   mskDate(0).Text = "__/__/____"
   txtCost.Text = ""
   txtIncreaseAge.Text = ""
   txtRemark.Text = ""
   
   Call SwitchDisplayOverhaul(True)
   
   Call mCArray.Clear
   Call mCGridEx.DataClear
   Call mCGridEx.Rebind
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearData")
   err.Raise gErrhandler.LastErrNo, "ClearData_Detail", gErrhandler.LastErrMsg
End Sub

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   mScreenMasterMode.Mode = Initial
   Call bSetUI(mScreenMasterMode.Mode)
   mCArray.Clear
   mCGridEx.Rebind
   Dim frm As frmEMSS523
   Set frm = New frmEMSS523
   Load frm
   frm.show vbModal
   If Not frm.gCancel Then
      mOVERHAUL_ID = Trim(frm.gOVERHAUL_ID)
      If Not LoadData Then
         Unload frm
         GoTo BEFORE_EXIT
      End If
      Call Chk_Enable_Master
   Else

   End If
   Unload frm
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

Private Sub Chk_Enable_Master()
On Error GoTo ErrHandle
If mOVERHAUL_ID = "" Then
   cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
   cmdEdit.Enabled = False
   cmdDelete.Enabled = False
   cmdSearch.Enabled = cBoolTag(cmdSearch.tag)
   cmdEdit.Visible = False
   cmdDelete.Visible = False
   cmdSearch.Visible = True
   cmdAdd.Visible = True
   cmdConfirm.Visible = False
Else
   cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
   cmdEdit.Enabled = cBoolTag(cmdEdit.tag) And (mStatus <> gSTATUS_OK)
   cmdDelete.Enabled = cBoolTag(cmdDelete.tag) And (mStatus <> gSTATUS_OK)
   cmdSearch.Enabled = cBoolTag(cmdSearch.tag)
   cmdEdit.Visible = True
   cmdDelete.Visible = True
   cmdSearch.Visible = True
   cmdAdd.Visible = True
   cmdConfirm.Visible = True
   cmdConfirm.Enabled = cBoolTag(cmdConfirm.tag) And (mStatus <> gSTATUS_OK)
End If

If gUser.Org_Center <> "Y" Then
   cmdAdd.Enabled = False
   cmdEdit.Enabled = False
   cmdDelete.Enabled = False
   cmdConfirm.Enabled = False
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Chk_Enable_Master")
   err.Raise gErrhandler.LastErrNo, "Chk_Enable_Master", gErrhandler.LastErrMsg
End Sub
Private Function GetEquipForOverHaul() As Boolean
On Error GoTo ErrHandle
   Dim i As Long
   Dim lngRecordCount As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   Dim pData() As String
   Dim strLike As String
   Dim pCode As String
   Dim pMsg As String
   Dim pMsgThai As String
   Dim temp As String
   Dim blnOver As Boolean
   Dim blnEOF As Boolean

   Dim out_DOH_ID As String
   Dim out_doh_no As String
   Dim out_DOH_NAME As String
   Dim out_OWNER_ORG_FULLCODE As String
   Dim out_OWNER_ORG_NAME As String
   Dim out_MAKE_MODEL_NAME As String
   Dim out_MAX_DOC_DATE As String
   Dim out_TOTAL_EXPENSE As String
   Dim out_REPAIR_REQ_ID As String
   Dim out_DOC_NO As String
   Dim out_doc_date  As String
   Dim out_REPAIR_ORG_FULLCODE As String
   Dim out_REPAIR_ORG_NAME As String
   Dim out_SUM_EXPENSE As String
   Dim out_CLOSE_DATE As String
   Dim out_INCREASE_AGE As String

   Dim lng_doc_date As Long
   Dim lng_DOC_NO As Long
   Dim lng_REPAIR_ORG_FULLCODE As Long
   Dim lng_REPAIR_ORG_NAME As Long
   Dim lng_CLOSE_DATE As Long
   Dim lng_SUM_EXPENSE As Long
   Dim lng_REPAIR_REQ_ID As Long

   GetEquipForOverHaul = False
   strServiceName = "E5_GetEquipForOverhaul"
   mCArray.Clear
   lngSin = gSASc.SASDAlloc
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If mDOH_ID <> "" Then
      If Not SASDAddVar(gSASc, lngSin, "DOH_ID", Trim(mDOH_ID)) Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   If mBUDGET_YEAR <> "" Then
      If Not SASDAddVar(gSASc, lngSin, "BUDGET_YEAR", mBUDGET_YEAR) Then
         GoTo BEFORE_EXIT
      End If
   End If

   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Get(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   lng_doc_date = 1
   lng_DOC_NO = 1
   lng_REPAIR_ORG_FULLCODE = 1
   lng_REPAIR_ORG_NAME = 1
   lng_CLOSE_DATE = 1
   lng_SUM_EXPENSE = 1
   lng_REPAIR_REQ_ID = 1
   
   out_DOH_ID = SASDGetValue(gSASc, lngSout, "DOH_ID")
   out_doh_no = SASDGetValue(gSASc, lngSout, "DOH_NO")
   out_DOH_NAME = SASDGetValue(gSASc, lngSout, "DOH_NAME")
   out_OWNER_ORG_FULLCODE = SASDGetValue(gSASc, lngSout, "OWNER_ORG_FULLCODE")
   out_OWNER_ORG_NAME = SASDGetValue(gSASc, lngSout, "OWNER_ORG_NAME")
   out_MAKE_MODEL_NAME = SASDGetValue(gSASc, lngSout, "MAKE_MODEL_NAME")
   out_MAX_DOC_DATE = SASDGetValue(gSASc, lngSout, "MAX_DOC_DATE")
   out_TOTAL_EXPENSE = SASDGetValue(gSASc, lngSout, "TOTAL_EXPENSE")
   out_INCREASE_AGE = SASDGetValue(gSASc, lngSout, "INCREASE_AGE")
   
   out_REPAIR_REQ_ID = SASDGetValue(gSASc, lngSout, "REPAIR_REQ_ID")
   out_DOC_NO = SASDGetValue(gSASc, lngSout, "DOC_NO")
   out_doc_date = SASDGetValue(gSASc, lngSout, "DOC_DATE")
   out_REPAIR_ORG_FULLCODE = SASDGetValue(gSASc, lngSout, "REPAIR_ORG_FULLCODE")
   out_REPAIR_ORG_NAME = SASDGetValue(gSASc, lngSout, "REPAIR_ORG_NAME")
   out_SUM_EXPENSE = SASDGetValue(gSASc, lngSout, "SUM_EXPENSE")
   out_CLOSE_DATE = SASDGetValue(gSASc, lngSout, "CLOSE_DATE")
   
   txtYear.Text = mBUDGET_YEAR
   mDOH_ID = out_DOH_ID
   txtMachineCode.Text = Format_Machine(out_doh_no)
   txtMachineDesc.Text = out_DOH_NAME
   txtOrgCode(0).Text = Format_OrgAddress(out_OWNER_ORG_FULLCODE)
   txtOrgDesc(0).Text = out_OWNER_ORG_NAME
   txtBrandRev.Text = out_MAKE_MODEL_NAME
   
   If mScreenMasterMode.Mode = Add Then
      If out_MAX_DOC_DATE <> "" Then
       mskDate(0).Text = ThaiDate(out_MAX_DOC_DATE)
      End If
      If out_TOTAL_EXPENSE <> "" Then
         txtCost.Text = Format_Number(out_TOTAL_EXPENSE, 2, True)
      End If
      If out_INCREASE_AGE <> "" Then
         txtIncreaseAge.Text = Format_Number(out_INCREASE_AGE, 0, True)
      End If
   End If
   lngRecordCount = val(gSASc.SASDGetValue(lngSout, "ROW_COUNT"))
   ReDim pData(COL_GRID.COL_COUNT - 1) As String
   For i = 1 To lngRecordCount
      lngRow = i - 1
      pData(COL_GRID.DOC_DATE) = Trim$(GetParam(out_doc_date, lng_doc_date, blnEOF))
      pData(COL_GRID.DOC_NO) = Trim$(GetParam(out_DOC_NO, lng_DOC_NO, blnEOF))
      pData(COL_GRID.REPAIR_ORG_FULLCODE) = Trim$(GetParam(out_REPAIR_ORG_FULLCODE, lng_REPAIR_ORG_FULLCODE, blnEOF))
      pData(COL_GRID.REPAIR_ORG_NAME) = Trim$(GetParam(out_REPAIR_ORG_NAME, lng_REPAIR_ORG_NAME, blnEOF))
      pData(COL_GRID.CLOSE_DATE) = Trim$(GetParam(out_CLOSE_DATE, lng_CLOSE_DATE, blnEOF))
      pData(COL_GRID.SUM_EXPENSE) = Trim$(GetParam(out_SUM_EXPENSE, lng_SUM_EXPENSE, blnEOF))
      pData(COL_GRID.REPAIR_REQ_ID) = Trim$(GetParam(out_REPAIR_REQ_ID, lng_REPAIR_REQ_ID, blnEOF))
      If pData(COL_GRID.DOC_DATE) <> "" Then
         pData(COL_GRID.DOC_DATE) = ThaiDate(pData(COL_GRID.DOC_DATE))
      End If
      
      If pData(COL_GRID.CLOSE_DATE) <> "" Then
         pData(COL_GRID.CLOSE_DATE) = ThaiDate(pData(COL_GRID.CLOSE_DATE))
      End If
      
      If pData(COL_GRID.SUM_EXPENSE) <> "" Then
         pData(COL_GRID.SUM_EXPENSE) = Format_Number(pData(COL_GRID.SUM_EXPENSE), 2, True)
      End If
      
      If pData(COL_GRID.REPAIR_ORG_NAME) <> "" Then
         pData(COL_GRID.REPAIR_ORG_NAME) = Format_OrgAddress(pData(COL_GRID.REPAIR_ORG_FULLCODE)) & ":" & pData(COL_GRID.REPAIR_ORG_NAME)
      End If
      
      If Not mCArray.Add(pData) Then
         GoTo BEFORE_EXIT
      End If
   Next i
   
   mCGridEx.Rebind
   
   GetEquipForOverHaul = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetEquipForOverHaul")
   err.Raise gErrhandler.LastErrNo, "GetEquipForOverHaul", gErrhandler.LastErrMsg
End Function

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
   Dim i As Long
   Dim lngRecordCount As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   Dim pData() As String
   Dim strLike As String
   Dim pCode As String
   Dim pMsg As String
   Dim pMsgThai As String
   Dim temp As String
   Dim blnOver As Boolean
   Dim blnEOF As Boolean
   
   Dim out_BUDGET_YEAR As String
   Dim out_DOH_ID As String
   Dim out_doh_no As String
   Dim out_DOH_NAME As String
   Dim out_ORG_FULLCODE As String
   Dim out_ORG_NAME As String
   Dim out_MAKE_MODEL_NAME As String
   Dim out_USABLE_DATE As String
   Dim out_COST As String
   Dim out_INCREASE_AGE As String
   Dim out_OVERHAUL_FLAG As String
   Dim out_remark As String
   Dim out_status As String
   Dim out_CREATE_USER As String
   Dim out_CREATE_DATETIME As String
   Dim out_UPDATE_USER As String
   Dim out_UPDATE_DATETIME As String
   Dim out_doc_date As String
   Dim out_DOC_NO As String
   Dim out_REPAIR_ORG_FULLCODE As String
   Dim out_REPAIR_ORG_NAME As String
   Dim out_CLOSE_DATE As String
   Dim out_SUM_EXPENSE  As String

   Dim lng_doc_date As Long
   Dim lng_DOC_NO As Long
   Dim lng_REPAIR_ORG_FULLCODE As Long
   Dim lng_REPAIR_ORG_NAME As Long
   Dim lng_CLOSE_DATE As Long
   Dim lng_SUM_EXPENSE As Long

   LoadData = False
   strServiceName = "E5_GetOverhaul"
   mCArray.Clear
   lngSin = gSASc.SASDAlloc
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If mOVERHAUL_ID <> "" Then
      If Not SASDAddVar(gSASc, lngSin, "OVERHAUL_ID", mOVERHAUL_ID) Then
         GoTo BEFORE_EXIT
      End If
   End If

   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   lng_doc_date = 1
   lng_DOC_NO = 1
   lng_REPAIR_ORG_FULLCODE = 1
   lng_REPAIR_ORG_NAME = 1
   lng_CLOSE_DATE = 1
   lng_SUM_EXPENSE = 1
   
   out_BUDGET_YEAR = SASDGetValue(gSASc, lngSout, "BUDGET_YEAR")
   out_DOH_ID = SASDGetValue(gSASc, lngSout, "DOH_ID")
   out_doh_no = SASDGetValue(gSASc, lngSout, "DOH_NO")
   out_DOH_NAME = SASDGetValue(gSASc, lngSout, "DOH_NAME")
   out_ORG_FULLCODE = SASDGetValue(gSASc, lngSout, "ORG_FULLCODE")
   out_ORG_NAME = SASDGetValue(gSASc, lngSout, "ORG_NAME")
   out_MAKE_MODEL_NAME = SASDGetValue(gSASc, lngSout, "MAKE_MODEL_NAME")
   out_USABLE_DATE = SASDGetValue(gSASc, lngSout, "USABLE_DATE")
   out_COST = SASDGetValue(gSASc, lngSout, "COST")
   out_INCREASE_AGE = SASDGetValue(gSASc, lngSout, "INCREASE_AGE")
   out_remark = SASDGetValue(gSASc, lngSout, "REMARK")
   out_status = SASDGetValue(gSASc, lngSout, "STATUS")
   out_CREATE_USER = SASDGetValue(gSASc, lngSout, "CREATE_USER")
   out_CREATE_DATETIME = SASDGetValue(gSASc, lngSout, "CREATE_DATETIME")
   out_UPDATE_USER = SASDGetValue(gSASc, lngSout, "UPDATE_USER")
   out_UPDATE_DATETIME = SASDGetValue(gSASc, lngSout, "UPDATE_DATETIME")
   out_OVERHAUL_FLAG = SASDGetValue(gSASc, lngSout, "OVERHAUL_FLAG")
   
   out_doc_date = SASDGetValue(gSASc, lngSout, "DOC_DATE")
   out_DOC_NO = SASDGetValue(gSASc, lngSout, "DOC_NO")
   out_REPAIR_ORG_FULLCODE = SASDGetValue(gSASc, lngSout, "REPAIR_ORG_FULLCODE")
   out_REPAIR_ORG_NAME = SASDGetValue(gSASc, lngSout, "REPAIR_ORG_NAME")
   out_CLOSE_DATE = SASDGetValue(gSASc, lngSout, "CLOSE_DATE")
   out_SUM_EXPENSE = SASDGetValue(gSASc, lngSout, "SUM_EXPENSE")

   txtYear.Text = out_BUDGET_YEAR
   mBUDGET_YEAR = out_BUDGET_YEAR
   mDOH_ID = out_DOH_ID
   txtMachineCode.Text = Format_Machine(out_doh_no)
   txtMachineDesc.Text = out_DOH_NAME
   txtOrgDesc(0).Text = out_ORG_NAME
   txtOrgCode(0).Text = Format_OrgAddress(out_ORG_FULLCODE)
   txtBrandRev.Text = out_MAKE_MODEL_NAME
   If out_USABLE_DATE <> "" Then
    mskDate(0).Text = ThaiDate(out_USABLE_DATE)
   End If
   If out_COST <> "" Then
      txtCost.Text = Format_Number(out_COST, 2, True)
   End If
   txtIncreaseAge.Text = out_INCREASE_AGE
   If out_OVERHAUL_FLAG = "Y" Then
      Call SwitchDisplayOverhaul(True)
   Else
      Call SwitchDisplayOverhaul(False)
   End If
   txtRemark.Text = out_remark
   txtUserCreate.Text = out_CREATE_USER
   If out_CREATE_DATETIME <> "" Then
      txtDateCreate.Text = ThaiDate(out_CREATE_DATETIME)
   End If
   txtUserModify.Text = out_UPDATE_USER
   If out_UPDATE_DATETIME <> "" Then
      txtDateModify.Text = ThaiDate(out_UPDATE_DATETIME)
   End If
   mStatus = out_status
   lngRecordCount = val(gSASc.SASDGetValue(lngSout, "ROW_COUNT"))
   ReDim pData(COL_GRID.COL_COUNT - 1) As String
   For i = 1 To lngRecordCount
      lngRow = i - 1
      pData(COL_GRID.DOC_DATE) = Trim$(GetParam(out_doc_date, lng_doc_date, blnEOF))
      pData(COL_GRID.DOC_NO) = Trim$(GetParam(out_DOC_NO, lng_DOC_NO, blnEOF))
      pData(COL_GRID.REPAIR_ORG_FULLCODE) = Trim$(GetParam(out_REPAIR_ORG_FULLCODE, lng_REPAIR_ORG_FULLCODE, blnEOF))
      pData(COL_GRID.REPAIR_ORG_NAME) = Trim$(GetParam(out_REPAIR_ORG_NAME, lng_REPAIR_ORG_NAME, blnEOF))
      pData(COL_GRID.CLOSE_DATE) = Trim$(GetParam(out_CLOSE_DATE, lng_CLOSE_DATE, blnEOF))
      pData(COL_GRID.SUM_EXPENSE) = Trim$(GetParam(out_SUM_EXPENSE, lng_SUM_EXPENSE, blnEOF))
      If pData(COL_GRID.DOC_DATE) <> "" Then
         pData(COL_GRID.DOC_DATE) = ThaiDate(pData(COL_GRID.DOC_DATE))
      End If
      
      If pData(COL_GRID.CLOSE_DATE) <> "" Then
         pData(COL_GRID.CLOSE_DATE) = ThaiDate(pData(COL_GRID.CLOSE_DATE))
      End If
      
      If pData(COL_GRID.SUM_EXPENSE) <> "" Then
         pData(COL_GRID.SUM_EXPENSE) = Format_Number(pData(COL_GRID.SUM_EXPENSE), 2, True)
      End If
      
      If pData(COL_GRID.REPAIR_ORG_NAME) <> "" Then
         pData(COL_GRID.REPAIR_ORG_NAME) = Format_OrgAddress(pData(COL_GRID.REPAIR_ORG_FULLCODE)) & ":" & pData(COL_GRID.REPAIR_ORG_NAME)
      End If
      
      If Not mCArray.Add(pData) Then
         GoTo BEFORE_EXIT
      End If
   Next i
   
   mCGridEx.Rebind
   
   LoadData = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function
'###############################################
'##                                         Sub & Function                                            ##
'###############################################

Private Sub ClearField()
On Error GoTo ErrHandle

   Dim obj As control
   For Each obj In Me
      If (TypeOf obj Is SmartTextBox) Then
         obj.Text = ""
      End If
      If (TypeOf obj Is ComboBox) Then
         obj.Text = ""
         obj.listindex = -1
      End If
   Next obj
   
   Call SwitchDisplayOverhaul(True)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Function bSetUI(ByVal enScrMode As Enum_ScrMode) As Boolean
On Error GoTo ErrHandle
Dim sBlank As String
Dim UI As control
sBlank = ""
   Select Case enScrMode
      Case Enum_ScrMode.Initial
         cmdAdd.Enabled = cBoolTag(cmdAdd.tag)        'True
         cmdEdit.Enabled = False
         cmdDelete.Enabled = False
         cmdSearch.Enabled = cBoolTag(cmdSearch.tag)
         cmdConfirm.Enabled = False
         cmdAdd.Visible = True
         cmdEdit.Visible = False
         cmdDelete.Visible = False
         cmdSearch.Visible = True
         cmdSave.Visible = False
         cmdConfirm.Visible = False
         cmdDoc.Visible = False
         cmdCancel.Visible = False
         cmdExit.Visible = True
         
         For Each UI In Controls
            If TypeOf UI Is SmartTextBox Then
                  UI.Locked = True
                  UI.Enabled = False
                  UI.TabStop = False
                  UI.Text = ""
                  UI.tag = ""
                  If UI.name = txtCost.name Or UI.name = txtIncreaseAge.name Or UI.name = txtRemark.name Then
                     UI.Enabled = True
                  End If
            ElseIf TypeOf UI Is MaskEdBox Then
               UI.Enabled = False
               If UI.name = mskDate(0).name Then
                  UI.Text = "__/__/____"
               End If
               
            ElseIf TypeOf UI Is CommandButton Then
               If UI.name = cmdExit.name Then
                  UI.Enabled = True
               ElseIf UI.name = cmdAdd.name Or UI.name = cmdSearch.name Then
'                  UI.enabled = True
                  UI.Enabled = cBoolTag(UI.tag)
               Else
                  UI.Enabled = False
               End If
            ElseIf TypeOf UI Is OptionButton Then
               UI.Enabled = False
            End If
         Next
      Case Enum_ScrMode.Add
         cmdAdd.Enabled = False
         cmdSave.Enabled = True
         cmdCancel.Enabled = True
         cmdEdit.Visible = False
         cmdDelete.Visible = False
         cmdSearch.Visible = False
         cmdConfirm.Visible = False
         cmdSave.Visible = True
         cmdDoc.Visible = True
         cmdCancel.Visible = True
         cmdExit.Visible = False
         mOVERHAUL_ID = ""
         For Each UI In Controls
            If TypeOf UI Is SmartTextBox Then
                  UI.Locked = True
                  UI.Enabled = False
                  UI.TabStop = False
                  UI.Text = ""
                  UI.tag = ""
                  If UI.name = txtCost.name Or UI.name = txtIncreaseAge.name Or UI.name = txtRemark.name Then
                     UI.Enabled = True
                     UI.Locked = False
                  End If
            ElseIf TypeOf UI Is MaskEdBox Then
               UI.Enabled = True
               If UI.name = mskDate(0).name Then
                  UI.Text = "__/__/____"
               End If
            ElseIf TypeOf UI Is CommandButton Then
               If UI.name = cmdDoc.name Or UI.name = cmdSave.name Or UI.name = cmdCancel.name Or UI.name = cmdDate(0).name Then
                  UI.Enabled = True
               Else
                  UI.Enabled = False
               End If
            ElseIf TypeOf UI Is OptionButton Then
               UI.Enabled = False
            End If
         Next
      Case Enum_ScrMode.Edit
         cmdEdit.Enabled = False
         cmdSave.Enabled = True
         cmdCancel.Enabled = True
         cmdAdd.Visible = False
         cmdDelete.Visible = False
         cmdSearch.Visible = False
         cmdConfirm.Visible = False
         cmdSave.Visible = True
         cmdCancel.Visible = True
         cmdExit.Visible = False
         cmdDoc.Visible = False
         For Each UI In Controls
            If TypeOf UI Is SmartTextBox Then
                  UI.Locked = True
                  UI.Enabled = False
                  UI.TabStop = False
                  If UI.name = txtCost.name Or UI.name = txtIncreaseAge.name Or UI.name = txtRemark.name Then
                     UI.Enabled = True
                     UI.Locked = (mStatus <> "" And mStatus = gSTATUS_OK)
                  End If
            ElseIf TypeOf UI Is MaskEdBox Then
               If UI.name = mskDate(0).name Then
                  UI.Enabled = (mStatus <> gSTATUS_OK)
               Else
                  UI.Enabled = True
               End If
            ElseIf TypeOf UI Is CommandButton Then
               If UI.name = cmdSave.name Or UI.name = cmdCancel.name Or (UI.name = cmdDate(0).name And (mStatus <> gSTATUS_OK)) Then
                  UI.Enabled = True
               ElseIf UI.name = "cmdFind" Then
                  If UI.Index = 0 Then
                     UI.Enabled = True
                  Else
                     UI.Enabled = False
                  End If
               Else
                  UI.Enabled = False
               End If
            ElseIf TypeOf UI Is OptionButton Then
               UI.Enabled = False
            End If
         Next
   End Select
   
   If gUser.Org_Center <> "Y" Then
      cmdAdd.Enabled = False
      cmdEdit.Enabled = False
      cmdDelete.Enabled = False
      cmdConfirm.Enabled = False
   End If
   
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "bSetUI")
   err.Raise gErrhandler.LastErrNo, "bSetUI", gErrhandler.LastErrMsg
End Function

Private Sub SwitchDisplayOverhaul(ByVal bOverhaul As Boolean)
   If bOverhaul = True Then
      optOverHaul.value = True
      optMultiply.value = False
      lblIncreaseAgeMonths.Visible = False
      lblIncreaseAge.Visible = True
   Else
      optOverHaul.value = False
      optMultiply.value = True
      lblIncreaseAgeMonths.Visible = True
      lblIncreaseAge.Visible = False
   End If
End Sub

Private Sub optMultiply_Click()
   Call SwitchDisplayOverhaul(False)
End Sub

Private Sub optOverHaul_Click()
   Call SwitchDisplayOverhaul(True)
End Sub
