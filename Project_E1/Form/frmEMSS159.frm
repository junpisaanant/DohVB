VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmEMSS159 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7995
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11685
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7995
   ScaleWidth      =   11685
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdPrint 
      Caption         =   "นำลงไฟล์"
      Height          =   375
      Left            =   60
      TabIndex        =   16
      Top             =   6600
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10275
      TabIndex        =   19
      Top             =   6600
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   2100
      Left            =   0
      TabIndex        =   23
      Top             =   0
      Width           =   11625
      Begin VB.ComboBox cboStatus 
         Height          =   315
         ItemData        =   "frmEMSS159.frx":0000
         Left            =   6225
         List            =   "frmEMSS159.frx":0002
         Style           =   2  'Dropdown List
         TabIndex        =   39
         Top             =   1680
         Width           =   2145
      End
      Begin VB.CommandButton cmdSelectColumn 
         Caption         =   "..."
         Height          =   315
         Left            =   2115
         Style           =   1  'Graphical
         TabIndex        =   13
         TabStop         =   0   'False
         Top             =   1680
         Width           =   420
      End
      Begin VB.ComboBox cboSort 
         Height          =   315
         ItemData        =   "frmEMSS159.frx":0004
         Left            =   6225
         List            =   "frmEMSS159.frx":0006
         Style           =   2  'Dropdown List
         TabIndex        =   12
         Top             =   1335
         Width           =   3100
      End
      Begin VB.ComboBox cboEquipStatus 
         Height          =   315
         Left            =   6225
         List            =   "frmEMSS159.frx":000A
         Style           =   2  'Dropdown List
         TabIndex        =   11
         Top             =   970
         Width           =   3100
      End
      Begin EMS.SmartTextBox txtYear_From 
         Height          =   315
         Left            =   2115
         TabIndex        =   9
         Top             =   1335
         Width           =   800
         _ExtentX        =   1402
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin VB.CommandButton cmdIn_id 
         Caption         =   "..."
         Height          =   315
         Left            =   2940
         Style           =   1  'Graphical
         TabIndex        =   1
         TabStop         =   0   'False
         Top             =   240
         Width           =   375
      End
      Begin VB.CommandButton cmdOrgId_From 
         Caption         =   "..."
         Height          =   315
         Left            =   2940
         Style           =   1  'Graphical
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   620
         Width           =   375
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   375
         Left            =   10300
         TabIndex        =   15
         Top             =   660
         Width           =   1215
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   375
         Left            =   10300
         TabIndex        =   14
         Top             =   240
         Width           =   1215
      End
      Begin VB.CommandButton cmdOrgId_To 
         Caption         =   "..."
         Height          =   315
         Left            =   7040
         Style           =   1  'Graphical
         TabIndex        =   7
         TabStop         =   0   'False
         Top             =   620
         Width           =   375
      End
      Begin VB.CommandButton cmdIn_id_to 
         Caption         =   "..."
         Height          =   315
         Left            =   7040
         Style           =   1  'Graphical
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   240
         Width           =   375
      End
      Begin VB.CommandButton cmdDohNo 
         Caption         =   "..."
         Height          =   315
         Left            =   3360
         Style           =   1  'Graphical
         TabIndex        =   24
         TabStop         =   0   'False
         Top             =   970
         Width           =   375
      End
      Begin EMS.SmartTextBox txtEngId_From 
         Height          =   315
         Left            =   2115
         TabIndex        =   0
         Top             =   240
         Width           =   800
         _ExtentX        =   1402
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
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
      Begin EMS.SmartTextBox txtOrgName_From 
         Height          =   315
         Left            =   3345
         TabIndex        =   25
         TabStop         =   0   'False
         Top             =   615
         Width           =   2600
         _ExtentX        =   4577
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
      Begin EMS.SmartTextBox txtEngName_from 
         Height          =   315
         Left            =   3345
         TabIndex        =   26
         TabStop         =   0   'False
         Top             =   240
         Width           =   2600
         _ExtentX        =   4577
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
      Begin EMS.SmartTextBox txtEngId_To 
         Height          =   315
         Left            =   6225
         TabIndex        =   2
         Top             =   240
         Width           =   800
         _ExtentX        =   1402
         _ExtentY        =   556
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
      Begin EMS.SmartTextBox txtOrgName_To 
         Height          =   315
         Left            =   7440
         TabIndex        =   27
         TabStop         =   0   'False
         Top             =   615
         Width           =   2595
         _ExtentX        =   4577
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
      Begin EMS.SmartTextBox txtEngName_to 
         Height          =   315
         Left            =   7440
         TabIndex        =   28
         TabStop         =   0   'False
         Top             =   240
         Width           =   2595
         _ExtentX        =   4577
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
      Begin MSMask.MaskEdBox mskOrgid_from 
         Height          =   315
         Left            =   2115
         TabIndex        =   4
         Top             =   620
         Width           =   800
         _ExtentX        =   1402
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskOrgid_To 
         Height          =   315
         Left            =   6225
         TabIndex        =   6
         Top             =   615
         Width           =   800
         _ExtentX        =   1402
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskNum_id 
         Height          =   315
         Left            =   2115
         TabIndex        =   8
         Top             =   970
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   12
         Mask            =   "##-####-##-#"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtYear_To 
         Height          =   315
         Left            =   3255
         TabIndex        =   10
         Top             =   1335
         Width           =   795
         _ExtentX        =   1402
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin VB.Label lblStatus 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "สถานะ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5715
         TabIndex        =   40
         Top             =   1740
         Width           =   465
      End
      Begin VB.Label lblSelectColumn 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลือกคอลัมน์"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1125
         TabIndex        =   38
         Top             =   1733
         Width           =   870
      End
      Begin VB.Label lblEquipStatus 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "สถานะเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4800
         TabIndex        =   37
         Top             =   1023
         Width           =   1380
      End
      Begin VB.Label lblSort 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการเรียง"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   5025
         TabIndex        =   36
         Top             =   1395
         Width           =   1155
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   0
         Left            =   2980
         TabIndex        =   35
         Top             =   1395
         Width           =   180
      End
      Begin VB.Label lblYear 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "อายุการใช้งาน (ปี)"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   750
         TabIndex        =   34
         Top             =   1395
         Width           =   1245
      End
      Begin VB.Label lblEngId 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รหัสเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   795
         TabIndex        =   33
         Top             =   300
         Width           =   1200
      End
      Begin VB.Label lblOrgId 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ศูนย์เครื่องจักรกลต้นสังกัด"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   135
         TabIndex        =   32
         Top             =   673
         Width           =   1860
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   6000
         TabIndex        =   31
         Top             =   300
         Width           =   180
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   6000
         TabIndex        =   30
         Top             =   673
         Width           =   180
      End
      Begin VB.Label lblEquipNum 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "หมายเลขเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   435
         TabIndex        =   29
         Top             =   1023
         Width           =   1560
      End
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   585
      Left            =   1440
      TabIndex        =   21
      Top             =   6510
      Width           =   6045
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Height          =   375
         Left            =   5400
         TabIndex        =   18
         Top             =   150
         Width           =   375
      End
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File :"
         Height          =   285
         Left            =   120
         TabIndex        =   17
         Top             =   210
         Width           =   1095
      End
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1230
         TabIndex        =   22
         Top             =   180
         Width           =   4020
         _ExtentX        =   7091
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   14737632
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
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4365
      Left            =   0
      TabIndex        =   20
      Top             =   2130
      Width           =   11625
      _ExtentX        =   20505
      _ExtentY        =   7699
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
      FormatStyle(1)  =   "frmEMSS159.frx":000C
      FormatStyle(2)  =   "frmEMSS159.frx":00EC
      FormatStyle(3)  =   "frmEMSS159.frx":0248
      FormatStyle(4)  =   "frmEMSS159.frx":02F8
      FormatStyle(5)  =   "frmEMSS159.frx":03AC
      FormatStyle(6)  =   "frmEMSS159.frx":0484
      FormatStyle(7)  =   "frmEMSS159.frx":053C
      ImageCount      =   0
      PrinterProperties=   "frmEMSS159.frx":055C
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   7515
      Top             =   6600
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
End
Attribute VB_Name = "frmEMSS159"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmEMSS159"
Private Const SCREEN_ID = "EMSS159"
Private Const TITLE_NAME = "สืบค้นเครื่องจักรกล ตามคอลัมน์ที่ต้องการ"
Private Const FilterPic = "CSV (*.csv)|*.csv|Text (*.txt)|*.txt"

Private Const SELECT_COL = "Y"
Private Const NON_SELECT_COL = "N"
Private Const COL_COUNT = 40
Private mClsReport As clsReport
Private mErrCode As Long
Private mLock As clsLockUI
Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private mCArray_EquipStatus As CgrdArray
Private DOHID As String
Private COL(21) As Boolean
'Private ColumnName(COL_COUNT) As String
Private ColumnName() As String
Private ColumnCnt As Long

Private Const CONST_COL_COUNT_EQUIP_STATUS = 2
Private Enum COL_EQUIP_STATUS
   EQUIP_STATUS = 0
   EQUIP_STATUS_NAME
End Enum

'==================================== SUB PROGRAM ==============================

Private Function initGrid() As Boolean
On Error GoTo ErrHandle
   
   Dim RunningNum As Long
   Dim num As Long
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   num = 2
   RunningNum = 0: ReDim Preserve ColumnName(RunningNum)
   
   
   Call Grid_Init_Default(grdData, False, True, True)
   
   ColumnName(RunningNum) = "ลำดับที่"
   RunningNum = RunningNum + 1: ReDim Preserve ColumnName(RunningNum)
   
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 3, jgexAlignCenter)
   
   ColumnName(RunningNum) = "หมายเลขเครื่องจักรกล"
   RunningNum = RunningNum + 1: ReDim Preserve ColumnName(RunningNum)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 7, jgexAlignCenter)
   
   ColumnName(RunningNum) = "หมายเลขรหัสกรม"
   RunningNum = RunningNum + 1: ReDim Preserve ColumnName(RunningNum)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขกรม", 7, jgexAlignCenter)
   
   ColumnName(RunningNum) = "เลขทะเบียน"
   RunningNum = RunningNum + 1: ReDim Preserve ColumnName(RunningNum)
   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขทะเบียน", 6, jgexAlignLeft)
   
   If COL(0) = True Then
      ColumnName(RunningNum) = "รหัสศูนย์เครื่องจักรกลต้นสังกัด"
      RunningNum = RunningNum + 1: ReDim Preserve ColumnName(RunningNum)
      num = num + 1
      Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสศูนย์เครื่องจักรกลต้นสังกัด", 8, jgexAlignCenter)
   End If
   
   If COL(1) = True Then
      ColumnName(RunningNum) = "ชื่อศูนย์เครื่องจักรกลต้นสังกัด"
      RunningNum = RunningNum + 1: ReDim Preserve ColumnName(RunningNum)
      num = num + 1
      Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อศูนย์เครื่องจักรกลต้นสังกัด", 8, jgexAlignLeft)
   End If
   
   If COL(2) = True Then
      ColumnName(RunningNum) = "สถานะเครื่องจักรกล"
      RunningNum = RunningNum + 1: ReDim Preserve ColumnName(RunningNum)
      num = num + 1
      Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะเครื่องจักรกล", 8, jgexAlignLeft)
   End If
   
   If COL(3) = True Then
      ColumnName(RunningNum) = "วันที่ของสถานะ"
      RunningNum = RunningNum + 1: ReDim Preserve ColumnName(RunningNum)
      num = num + 1
      Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ของสถานะ", 8, jgexAlignCenter)
   End If
   
   If COL(4) = True Then
      ColumnName(RunningNum) = "ราคาซื้อหรือได้มา"
      RunningNum = RunningNum + 1: ReDim Preserve ColumnName(RunningNum)
      num = num + 1
      Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาซื้อหรือได้มา", 8, jgexAlignRight)
   End If
   
   If COL(5) = True Then
      ColumnName(RunningNum) = "อายุการใช้งานมาตรฐาน"
      RunningNum = RunningNum + 1: ReDim Preserve ColumnName(RunningNum)
      num = num + 1
      Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อายุการใช้งานมาตรฐาน", 8, jgexAlignRight)
   End If
   
   If COL(6) = True Then
      ColumnName(RunningNum) = "ชั่วโมงการทำงานมาตรฐานต่อวัน"
      RunningNum = RunningNum + 1: ReDim Preserve ColumnName(RunningNum)
      num = num + 1
      Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชั่วโมงการทำงานมาตรฐานต่อวัน", 8, jgexAlignRight)
   End If
   
   If COL(7) = True Then
      ColumnName(RunningNum) = "เวลาเป้าหมายต่อปี"
      RunningNum = RunningNum + 1: ReDim Preserve ColumnName(RunningNum)
      num = num + 1
      Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เวลาเป้าหมายต่อปี", 8, jgexAlignRight)
   End If
   
   If COL(8) = True Then
      ColumnName(RunningNum) = "รหัสเครื่องจักรกล"
      RunningNum = RunningNum + 1: ReDim Preserve ColumnName(RunningNum)
      num = num + 1
      Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสเครื่องจักรกล", 8, jgexAlignCenter)
   End If
   
   If COL(9) = True Then
      ColumnName(RunningNum) = "ชื่อประเภทเครื่องจักรกล"
      RunningNum = RunningNum + 1: ReDim Preserve ColumnName(RunningNum)
      num = num + 1
      Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อประเภทเครื่องจักรกล", 8, jgexAlignLeft)
   End If
   
   If COL(10) = True Then
      ColumnName(RunningNum) = "รหัสกลุ่มเครื่องจักรกล"
      RunningNum = RunningNum + 1: ReDim Preserve ColumnName(RunningNum)
      num = num + 1
      Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสกลุ่มเครื่องจักรกล", 8, jgexAlignCenter)
   End If
   
   If COL(11) = True Then
      ColumnName(RunningNum) = "ชื่อกลุ่มเครื่องจักรกล"
      RunningNum = RunningNum + 1: ReDim Preserve ColumnName(RunningNum)
      num = num + 1
      Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อกลุ่มเครื่องจักรกล", 8, jgexAlignLeft)
   End If
   
   If gCurrBudgetEquipType = "F" Then
           If COL(12) = True Then
           ColumnName(RunningNum) = "ประเภทอัตราค่าเช่า"
           RunningNum = RunningNum + 1: ReDim Preserve ColumnName(RunningNum)
           num = num + 1
           Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทอัตราค่าเช่า ", 8, jgexAlignLeft)
        End If
        
        If COL(13) = True Then
           ColumnName(RunningNum) = "บัญชีค่าเช่า"
           RunningNum = RunningNum + 1: ReDim Preserve ColumnName(RunningNum)
           num = num + 1
           Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "บัญชีค่าเช่า", 8, jgexAlignLeft)
        End If
        
        If COL(14) = True Then
           ColumnName(RunningNum) = "ประเภทการเช่า"
           RunningNum = RunningNum + 1: ReDim Preserve ColumnName(RunningNum)
           num = num + 1
           Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทการเช่า", 8, jgexAlignLeft)
        End If
        
        If COL(15) = True Then
           num = num + 21
           
           Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ช่วงการปรับอัตราค่าเช่า (เดือน)", 6, jgexAlignRight)
           Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 1", 4, jgexAlignRight)
           Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 2", 4, jgexAlignRight)
           Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 3", 4, jgexAlignRight)
           Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 4", 4, jgexAlignRight)
           Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 5", 4, jgexAlignRight)
           Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 6", 4, jgexAlignRight)
           Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 7", 4, jgexAlignRight)
           Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 8", 4, jgexAlignRight)
           Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 9", 4, jgexAlignRight)
           Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 10", 4, jgexAlignRight)
           Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 11", 4, jgexAlignRight)
           Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 12", 4, jgexAlignRight)
           Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 13", 4, jgexAlignRight)
           Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 14", 4, jgexAlignRight)
           Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 15", 4, jgexAlignRight)
           Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 16", 4, jgexAlignRight)
           Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 17", 4, jgexAlignRight)
           Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 18", 4, jgexAlignRight)
           Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 19", 4, jgexAlignRight)
           Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 20", 4, jgexAlignRight)
        
           ColumnName(RunningNum) = "ช่วงการปรับอัตราค่าเช่า"
           RunningNum = RunningNum + 1: ReDim Preserve ColumnName(RunningNum)
           ColumnName(RunningNum) = "ขั้นที่ 1"
           RunningNum = RunningNum + 1: ReDim Preserve ColumnName(RunningNum)
           ColumnName(RunningNum) = "ขั้นที่ 2"
           RunningNum = RunningNum + 1: ReDim Preserve ColumnName(RunningNum)
           ColumnName(RunningNum) = "ขั้นที่ 3"
           RunningNum = RunningNum + 1: ReDim Preserve ColumnName(RunningNum)
           ColumnName(RunningNum) = "ขั้นที่ 4"
           RunningNum = RunningNum + 1: ReDim Preserve ColumnName(RunningNum)
           ColumnName(RunningNum) = "ขั้นที่ 5"
           RunningNum = RunningNum + 1: ReDim Preserve ColumnName(RunningNum)
           ColumnName(RunningNum) = "ขั้นที่ 6"
           RunningNum = RunningNum + 1: ReDim Preserve ColumnName(RunningNum)
           ColumnName(RunningNum) = "ขั้นที่ 7"
           RunningNum = RunningNum + 1: ReDim Preserve ColumnName(RunningNum)
           ColumnName(RunningNum) = "ขั้นที่ 8"
           RunningNum = RunningNum + 1: ReDim Preserve ColumnName(RunningNum)
           ColumnName(RunningNum) = "ขั้นที่ 9"
           RunningNum = RunningNum + 1: ReDim Preserve ColumnName(RunningNum)
           ColumnName(RunningNum) = "ขั้นที่ 10"
           RunningNum = RunningNum + 1: ReDim Preserve ColumnName(RunningNum)
           ColumnName(RunningNum) = "ขั้นที่ 11"
           RunningNum = RunningNum + 1: ReDim Preserve ColumnName(RunningNum)
           ColumnName(RunningNum) = "ขั้นที่ 12"
           RunningNum = RunningNum + 1: ReDim Preserve ColumnName(RunningNum)
           ColumnName(RunningNum) = "ขั้นที่ 13"
           RunningNum = RunningNum + 1: ReDim Preserve ColumnName(RunningNum)
           ColumnName(RunningNum) = "ขั้นที่ 14"
           RunningNum = RunningNum + 1: ReDim Preserve ColumnName(RunningNum)
           ColumnName(RunningNum) = "ขั้นที่ 15"
           RunningNum = RunningNum + 1: ReDim Preserve ColumnName(RunningNum)
           ColumnName(RunningNum) = "ขั้นที่ 16"
           RunningNum = RunningNum + 1: ReDim Preserve ColumnName(RunningNum)
           ColumnName(RunningNum) = "ขั้นที่ 17"
           RunningNum = RunningNum + 1: ReDim Preserve ColumnName(RunningNum)
           ColumnName(RunningNum) = "ขั้นที่ 18"
           RunningNum = RunningNum + 1: ReDim Preserve ColumnName(RunningNum)
           ColumnName(RunningNum) = "ขั้นที่ 19"
           RunningNum = RunningNum + 1: ReDim Preserve ColumnName(RunningNum)
           ColumnName(RunningNum) = "ขั้นที่ 20"
           RunningNum = RunningNum + 1: ReDim Preserve ColumnName(RunningNum)
        End If
        
   End If
   
   
   m_TotalWidth = 40

   Call modUtil.CrateGrid(grdData, m_GXColumns, m_TotalWidth, 350)
   'Call mCArray.init(num)
   Call mCArray.init(COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   grdData.AllowEdit = False
   
   ColumnCnt = num

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initGrid")
   Err.Raise gErrhandler.LastErrNo, "initGrid", gErrhandler.LastErrMsg
End Function

Private Sub ClearField()
On Error GoTo ErrHandle

   Dim obj As control
   For Each obj In Me
       If (TypeOf obj Is SmartTextBox) Then
           obj.Text = ""
       End If
       
      If TypeOf obj Is ComboBox Then
         obj.listindex = -1
      End If
      
      If TypeOf obj Is MaskEdBox Then
         obj.Text = ClearMskEd(obj)
      End If
      
   Next obj
   

   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEx.Rebind
   End If


   cmdPrint.enabled = False
   cmdToFile.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False
   cboStatus.listindex = 0

   mLock.UnlockUI
   txtEngId_From.SetFocus

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Function ValidateEng_id(ByRef txt As control, ByRef txtName As control, ByRef sDetail As String) As Boolean
On Error GoTo ErrHandle
Dim sName As String

   ValidateEng_id = False

   If Trim$(txt.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, sDetail, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txt.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not IsNumeric(txt.Text) Or Len(Trim$(txt.Text)) < 2 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, sDetail, , "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txt.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not LoadDataEng_id(txt.Text, sName) Then
      mLock.UnlockUI
      txt.SetFocus
      GoTo BEFORE_EXIT
   Else
      txtName.Text = sName
   End If

   ValidateEng_id = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateEng_id")
   Err.Raise gErrhandler.LastErrNo, "ValidateEng_id", gErrhandler.LastErrMsg
End Function

Private Function Validate_MskDoh_id(ByVal MskEd As MaskEdBox) As Boolean
On Error GoTo ErrHandle

 Dim sFormat As String
 Dim intLenght As Integer

   Validate_MskDoh_id = False

   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then  'ในเงินทุน
      sFormat = gConstMachineFormat9
      intLenght = 9
   Else 'นอกเงินทุน
      sFormat = gConstMachineFormat8
      intLenght = 8
   End If

   If Len(Replace(Replace(MskEd.Text, "-", ""), "_", "")) < intLenght Then
     Call GetResMsg(0, GetMsg(Invalid_Data, lblEquipNum.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
     GoTo BEFORE_EXIT
   Else
     Validate_MskDoh_id = True
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_MskDoh_id")
   Err.Raise gErrhandler.LastErrNo, "Validate_MskDoh_id", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False
   
   Dim ENG_ID_FROM As String
   Dim ENG_ID_TO As String
   Dim ORG_ID_FROM As String
   Dim ORG_ID_TO As String
   Dim YEAR_FROM As String
   Dim YEAR_TO As String
   Dim i As Long
   Dim flag As Boolean
   
   ENG_ID_FROM = Trim$(txtEngId_From.Text)
   ENG_ID_TO = Trim$(txtEngId_To.Text)
   ORG_ID_FROM = Trim$(mskOrgid_from.Text)
   ORG_ID_TO = Trim$(mskOrgid_To.Text)
   YEAR_FROM = Trim$(txtYear_From.Text)
   YEAR_TO = Trim$(txtYear_To.Text)
   flag = False
   
   If ENG_ID_FROM = "" And ENG_ID_TO = "" _
      And ORG_ID_FROM = gConstOrgFormat And ORG_ID_TO = gConstOrgFormat _
      And (mskNum_id.Text = gConstMachineFormat9 Or mskNum_id.Text = gConstMachineFormat8) _
      And YEAR_FROM = "" And YEAR_TO = "" _
      And cboEquipStatus.listindex = -1 And cboSort.listindex = -1 Then
      
      Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtEngId_From.SetFocus
      GoTo BEFORE_EXIT
   End If
   If cboSort.listindex = -1 Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblSort.Caption, " กรุณาระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      cboSort.SetFocus
      GoTo BEFORE_EXIT
   End If
   '******************ENG_ID***************'
   If ENG_ID_FROM <> "" Then
      If Not ValidateEng_id(txtEngId_From, txtEngName_from, lblEngId.Caption & "เริ่มต้น") Then GoTo BEFORE_EXIT
      If ENG_ID_TO = "" Then
         txtEngId_To.Text = txtEngId_From.Text
         If Not ValidateEng_id(txtEngId_To, txtEngName_to, lblEngId.Caption & "สิ้นสุด") Then GoTo BEFORE_EXIT
      End If
   End If
   If ENG_ID_TO <> "" Then
      If Not ValidateEng_id(txtEngId_To, txtEngName_to, lblEngId.Caption & "สิ้นสุด") Then GoTo BEFORE_EXIT
      If ENG_ID_FROM = "" Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblEngId.Caption, vbNewLine & "กรุณาใส่รหัสเริ่มต้นก่อนรหัสสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtEngId_From.SetFocus
         GoTo BEFORE_EXIT
      End If
      If val(ENG_ID_FROM) > val(ENG_ID_TO) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblEngId.Caption, vbNewLine & "กรุณาใส่รหัสเริ่มต้นน้อยกว่าหรือเท่ากับรหัสสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtEngId_To.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

   '******************ORG_ID***************'
   If ORG_ID_FROM <> gConstOrgFormat Then
      If right$(mskOrgid_from.Text, 2) = "__" Then mskOrgid_from.Text = Mid$(mskOrgid_from.Text, 1, 3) & "-00"
      If Not Validate_Org(mskOrgid_from, , lblOrgId.Caption & "เริ่มต้น") Then mLock.UnlockUI: mskOrgid_from.SetFocus: GoTo BEFORE_EXIT
      If Not LoadDataOrg(mskOrgid_from, txtOrgName_From, lblOrgId.Caption & "เริ่มต้น") Then mLock.UnlockUI: mskOrgid_from.SetFocus: GoTo BEFORE_EXIT
      If mskOrgid_To.Text = "___-__" Then
         mskOrgid_To.Text = mskOrgid_from.Text
         If right$(mskOrgid_To.Text, 2) = "__" Then mskOrgid_To.Text = Mid$(mskOrgid_To.Text, 1, 3) & "-00"
         If Not Validate_Org(mskOrgid_To, , lblOrgId.Caption & "สิ้นสุด") Then mLock.UnlockUI: mskOrgid_To.SetFocus: GoTo BEFORE_EXIT
         If Not LoadDataOrg(mskOrgid_To, txtOrgName_To, lblOrgId.Caption & "เริ่มต้น") Then mLock.UnlockUI: mskOrgid_To.SetFocus: GoTo BEFORE_EXIT
      End If
   End If
   If ORG_ID_TO <> gConstOrgFormat Then
      If right$(mskOrgid_To.Text, 2) = "__" Then mskOrgid_To.Text = Mid$(mskOrgid_To.Text, 1, 3) & "-00"
      If Not Validate_Org(mskOrgid_To, , lblOrgId.Caption & "สิ้นสุด") Then mLock.UnlockUI: mskOrgid_To.SetFocus: GoTo BEFORE_EXIT
      If Not LoadDataOrg(mskOrgid_To, txtOrgName_To, lblOrgId.Caption & "สิ้นสุด") Then mLock.UnlockUI: mskOrgid_To.SetFocus: GoTo BEFORE_EXIT
      If ORG_ID_FROM = gConstOrgFormat Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblOrgId.Caption, vbNewLine & "กรุณาใส่รหัสเริ่มต้นก่อนรหัสสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         mskOrgid_from.SetFocus
         GoTo BEFORE_EXIT
      End If
      ORG_ID_TO = Trim$(mskOrgid_To.Text)
      If val(Replace$(ORG_ID_FROM, "-", "")) > val(Replace$(ORG_ID_TO, "-", "")) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblOrgId.Caption, vbNewLine & "กรุณาใส่รหัสเริ่มต้นน้อยกว่าหรือเท่ากับรหัสสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         mskOrgid_To.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

   If Trim$(mskNum_id.Text) <> gConstMachineFormat9 And Trim$(mskNum_id.Text) <> gConstMachineFormat8 Then
      If Not Validate_MskDoh_id(mskNum_id) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblEquipNum.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         mskNum_id.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   '******************ECO_LIFE***************'
   If YEAR_TO = "" Then
         txtYear_To.Text = txtYear_From.Text
         YEAR_TO = txtYear_To.Text
   End If
      
   If YEAR_TO <> "" Then
      If YEAR_FROM = "" Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblYear.Caption, vbNewLine & "กรุณาใส่อายุการใช้งานเริ่มต้นก่อนอายุการใช้งานสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtYear_From.SetFocus
         GoTo BEFORE_EXIT
      End If
      If val(YEAR_FROM) > val(YEAR_TO) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblYear.Caption, vbNewLine & "กรุณาใส่อายุการใช้งานเริ่มต้นน้อยกว่าหรือเท่ากับอายุการใช้งานสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtYear_To.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   '******************COLUMN***************'
   
   For i = 0 To 21
      If COL(i) Then
         flag = True
         Exit For
      End If
   Next i
   
   If flag = False Then
      Call MsgBox("กรุณาเลือกคอลัมน์ที่ต้องการค้นหา", vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      cmdSelectColumn.SetFocus
      GoTo BEFORE_EXIT
   End If
      
'   If chkToFile.value Then
'      If Trim$(txtToFile.Text) <> "" Then
'         If Not Check_PathFile(Trim$(txtToFile.Text)) Then GoTo BEFORE_EXIT
'      End If
'   End If

   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function LoadDataSort() As Boolean
On Error GoTo ErrHandle

   cboSort.AddItem "ศูนย์เครื่องจักรกลต้นสังกัด"
   cboSort.AddItem "หมายเลขเครื่องจักรกล"

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataSort")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function LoadDataEquipStatus() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim sData As String
   Dim pData(CONST_COL_COUNT_EQUIP_STATUS) As String
   Dim i As Long

   'ข้อมูลสำหรับเก็บลง pipe
   Dim out_EQ_STATUS As String
   Dim out_EQ_STATUS_NAME As String
   
   'ตัวเลขบอกลำดับข้อมูลบน pipe
   Dim lng_EQ_STATUS As Long
   Dim lng_EQ_STATUS_NAME As Long
   Dim blnEOF As Boolean

   LoadDataEquipStatus = False

   Call mCArray_EquipStatus.init(CONST_COL_COUNT_EQUIP_STATUS)
   mCArray_EquipStatus.Clear
   
   cboEquipStatus.Clear

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not modUtil.CallService(gSaSc, "E1_LstEquipStatus", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   out_EQ_STATUS = SASDGetValue(gSaSc, rcode, "EQ_STATUS")
   out_EQ_STATUS_NAME = SASDGetValue(gSaSc, rcode, "EQ_STATUS_NAME")
   Rowcount = val(SASDGetValue(gSaSc, rcode, row_count))
   
   lng_EQ_STATUS = 1
   lng_EQ_STATUS_NAME = 1
   
   cboEquipStatus.AddItem ""
   For i = 0 To Rowcount - 1
      pData(COL_EQUIP_STATUS.EQUIP_STATUS) = Trim$(GetParam(out_EQ_STATUS, lng_EQ_STATUS, blnEOF))
      pData(COL_EQUIP_STATUS.EQUIP_STATUS_NAME) = Trim$(GetParam(out_EQ_STATUS_NAME, lng_EQ_STATUS_NAME, blnEOF))
      
      mCArray_EquipStatus.Add pData
      Call cboEquipStatus.AddItem(pData(COL_EQUIP_STATUS.EQUIP_STATUS_NAME))
   Next i

   LoadDataEquipStatus = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataEquipStatus")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function LoadDataEng_id(ByRef sEng_id As String, sName As String) As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim sData As String
   Dim sChek As String
   Dim sID As String
   Dim sType As String

   LoadDataEng_id = False

   sID = Trim$(sEng_id)

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE", sID) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "E1_GetEquipType", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode, , , , lblEngId.Caption) Then GoTo BEFORE_EXIT

   'Output Data
   sName = gSaSc.SASDGetValue(rcode, "EQ_TYPE_NAME")

   LoadDataEng_id = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataEng_id")
   Err.Raise gErrhandler.LastErrNo, "LoadDataEng_id", gErrhandler.LastErrMsg
End Function

Private Sub MycmdOrg_idClick(ByRef txt As control, ByRef txtName As control)
On Error GoTo ErrHandle

   Dim frm As frmEMSS138
   Dim sData As String

   Set frm = New frmEMSS138
   frm.gService_Type = gOrgLevel.Department
   frm.gAmphur_Level = "Y"
   Load frm
   frm.Show vbModal

   If Not frm.SelectCancel Then
      sData = frm.gORG_CODE & frm.gORG_SUBCODE
      txt.Text = Format_Org(sData)
      txtName.Text = frm.gORG_NAME
   End If
   mLock.UnlockUI
   txt.SetFocus
   Unload frm

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MycmdOrg_idClick")
   Err.Raise gErrhandler.LastErrNo, "MycmdOrg_idClick", gErrhandler.LastErrMsg
End Sub

Private Function LoadDataOrg(ByRef txt As control, ByRef txtName As control, ByRef txtMsgDetail As String) As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim sData As String
   Dim sDataOrg As String
   Dim aData(1) As String

   LoadDataOrg = False

   sDataOrg = Format_Org(txt.Text, False)
   aData(0) = Mid(sDataOrg, 1, 3)
   aData(1) = Mid(sDataOrg, 4, 2)

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "ORG_INT_TYPE", gOrgIntType.Internal) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE", aData(0)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_SUBCODE", aData(1)) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "E1_GetOrg", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode, , , , txtMsgDetail) Then GoTo BEFORE_EXIT 'mNew_Org_id = "":

   txtName.Text = gSaSc.SASDGetValue(rcode, "ORG_NAME")

   LoadDataOrg = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataOrg")
   Err.Raise gErrhandler.LastErrNo, "LoadDataOrg", gErrhandler.LastErrMsg
End Function

Private Function LoadData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim sData As String
   Dim i As Long
   Dim j As Long
   Dim TMP_COL(16) As String
'   Private Const CONST_COL_COUNT = ColumnCnt
   Dim pData(COL_COUNT) As String
   
   Dim EQ_Type_From As String
   Dim EQ_Type_To As String
   Dim ORG_From As String
   Dim ORG_To As String
   Dim ECO_LIFE_FROM As String
   Dim ECO_LIFE_TO As String
   Dim DohNo As String
   Dim EquipStatus As String
   Dim Status As String
   Dim Sort As String

'   'ข้อมูลสำหรับเก็บลง pipe
   Dim out_DOH_NO As String
   Dim out_EQ_NUM As String
   Dim out_LICENSE_NUM As String
   Dim out_ORG_FULLCODE As String
   Dim out_ORG_NAME As String
   Dim out_EQ_STATUS_NAME As String
   Dim out_EQ_STATUS_DATE As String
   Dim out_COST As String
   Dim out_ECO_LIFE_DOH As String
   Dim out_MIN_HOUR As String
   Dim out_MAX_HOUR As String
   Dim out_STD_TIME As String
   Dim out_EQ_TYPE_CODE As String
   Dim out_EQ_TYPE_NAME As String
   Dim out_RENT_GROUP_CODE As String
   Dim out_RENT_GROUP_NAME As String
   Dim out_RATE_DOH_FLAG As String
   Dim out_RATE_BOOK_TYPE As String
   Dim out_RENT_TYPE_CODE As String
   Dim out_RATE_STEP As String
   Dim out_RATE01_AMT As String
   Dim out_RATE02_AMT As String
   Dim out_RATE03_AMT As String
   Dim out_RATE04_AMT As String
   Dim out_RATE05_AMT As String
   Dim out_RATE06_AMT As String
   Dim out_RATE07_AMT As String
   Dim out_RATE08_AMT As String
   Dim out_RATE09_AMT As String
   Dim out_RATE10_AMT As String
   Dim out_RATE11_AMT As String
   Dim out_RATE12_AMT As String
   Dim out_RATE13_AMT As String
   Dim out_RATE14_AMT As String
   Dim out_RATE15_AMT As String
   Dim out_RATE16_AMT As String
   Dim out_RATE17_AMT As String
   Dim out_RATE18_AMT As String
   Dim out_RATE19_AMT As String
   Dim out_RATE20_AMT As String
   
   'ตัวเลขบอกลำดับข้อมูลบน pipe
   Dim lng_DOH_NO As Long
   Dim lng_EQ_NUM As Long
   Dim lng_LICENSE_NUM As Long
   Dim lng_ORG_FULLCODE As Long
   Dim lng_ORG_NAME As Long
   Dim lng_EQ_STATUS_NAME As Long
   Dim lng_EQ_STATUS_DATE As Long
   Dim lng_COST As Long
   Dim lng_ECO_LIFE_DOH As Long
   Dim lng_MIN_HOUR As Long
   Dim lng_MAX_HOUR As Long
   Dim lng_STD_TIME As Long
   Dim lng_EQ_TYPE_CODE As Long
   Dim lng_EQ_TYPE_NAME As Long
   Dim lng_RENT_GROUP_CODE As Long
   Dim lng_RENT_GROUP_NAME As Long
   Dim lng_RATE_DOH_FLAG As Long
   Dim lng_RATE_BOOK_TYPE As Long
   Dim lng_RENT_TYPE_CODE As Long
   
   Dim lng_RATE_STEP As Long
   Dim lng_RATE01_AMT As Long
   Dim lng_RATE02_AMT As Long
   Dim lng_RATE03_AMT As Long
   Dim lng_RATE04_AMT As Long
   Dim lng_RATE05_AMT As Long
   Dim lng_RATE06_AMT As Long
   Dim lng_RATE07_AMT As Long
   Dim lng_RATE08_AMT As Long
   Dim lng_RATE09_AMT As Long
   Dim lng_RATE10_AMT As Long
   Dim lng_RATE11_AMT As Long
   Dim lng_RATE12_AMT As Long
   Dim lng_RATE13_AMT As Long
   Dim lng_RATE14_AMT As Long
   Dim lng_RATE15_AMT As Long
   Dim lng_RATE16_AMT As Long
   Dim lng_RATE17_AMT As Long
   Dim lng_RATE18_AMT As Long
   Dim lng_RATE19_AMT As Long
   Dim lng_RATE20_AMT As Long
   Dim blnEOF As Boolean

   LoadData = False

   mCArray.Clear
   mCGridEx.Rebind
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   
   DohNo = Trim$(Replace(Trim$(Replace(mskNum_id.Text, "-", "")), "_", ""))
   
   EQ_Type_From = Trim$(txtEngId_From.Text)
   EQ_Type_To = Trim$(txtEngId_To.Text)

   If Trim$(mskOrgid_from.Text) <> gConstOrgFormat Then
      ORG_From = Format_Org(Trim$(mskOrgid_from.Text), False)
   End If
   If Trim$(mskOrgid_To.Text) <> gConstOrgFormat Then
      ORG_To = Format_Org(Trim$(mskOrgid_To.Text), False)
   End If

   ECO_LIFE_FROM = Trim$(txtYear_From.Text)
   ECO_LIFE_TO = Trim$(txtYear_To.Text)

   If cboEquipStatus.listindex > 0 Then
      EquipStatus = mCArray_EquipStatus(cboEquipStatus.listindex, COL_EQUIP_STATUS.EQUIP_STATUS)
   End If

   If cboSort.listindex <> -1 Then
      Sort = cboSort.listindex + 1
   End If
   
   Select Case cboStatus.listindex
    Case 1: Status = "Y"
    Case 2: Status = "D"
    Case Else: Status = ""
   End Select
   
   For j = 0 To 15
      If COL(j) = True Then
         TMP_COL(j) = SELECT_COL
      Else
         TMP_COL(j) = NON_SELECT_COL
      End If
   Next j
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FROM_EQ_TYPE_CODE", EQ_Type_From) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TO_EQ_TYPE_CODE", EQ_Type_To) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FROM_ORG_CODE", ORG_From) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TO_ORG_CODE", ORG_To) Then GoTo BEFORE_EXIT
   'If Not SASDAddVar(gSaSc, pSASD, "DOH_ID", DOHID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOH_NO", DohNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FROM_ECO_LIFE", ECO_LIFE_FROM) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TO_ECO_LIFE", ECO_LIFE_TO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_STATUS", EquipStatus) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DIS_STATUS", Status) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SRH_OPTION", Sort) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "COL01_CHK", TMP_COL(0)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "COL02_CHK", TMP_COL(1)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "COL03_CHK", TMP_COL(2)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "COL04_CHK", TMP_COL(3)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "COL05_CHK", TMP_COL(4)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "COL06_CHK", TMP_COL(5)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "COL07_CHK", TMP_COL(6)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "COL08_CHK", TMP_COL(7)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "COL09_CHK", TMP_COL(8)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "COL10_CHK", TMP_COL(9)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "COL11_CHK", TMP_COL(10)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "COL12_CHK", TMP_COL(11)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "COL13_CHK", TMP_COL(12)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "COL14_CHK", TMP_COL(13)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "COL15_CHK", TMP_COL(14)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "COL16_CHK", TMP_COL(15)) Then GoTo BEFORE_EXIT

   
   If Not modUtil.CallService(gSaSc, "E1_SrhEquip", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   Rowcount = val(SASDGetValue(gSaSc, rcode, row_count))
   out_DOH_NO = SASDGetValue(gSaSc, rcode, "DOH_NO")
   out_EQ_NUM = SASDGetValue(gSaSc, rcode, "EQ_NUM")
   'out_EQ_NUM = Format_DohId(out_EQ_NUM)
   out_LICENSE_NUM = SASDGetValue(gSaSc, rcode, "LICENSE_NUM")
   
   If COL(0) = True Then
      out_ORG_FULLCODE = SASDGetValue(gSaSc, rcode, "ORG_FULLCODE")
   End If
      
   If COL(1) = True Then
      out_ORG_NAME = SASDGetValue(gSaSc, rcode, "ORG_NAME")
   End If
      
   If COL(2) = True Then
      out_EQ_STATUS_NAME = SASDGetValue(gSaSc, rcode, "EQ_STATUS_NAME")
   End If
      
   If COL(3) = True Then
      out_EQ_STATUS_DATE = SASDGetValue(gSaSc, rcode, "EQ_STATUS_DATE")
   End If
      
   If COL(4) = True Then
      out_COST = SASDGetValue(gSaSc, rcode, "COST")
   End If
      
   If COL(5) = True Then
      out_ECO_LIFE_DOH = SASDGetValue(gSaSc, rcode, "ECO_LIFE_DOH")
   End If
      
   If COL(6) = True Then
      out_MIN_HOUR = SASDGetValue(gSaSc, rcode, "MIN_HOUR")
      out_MAX_HOUR = SASDGetValue(gSaSc, rcode, "MAX_HOUR")
   End If
      
   If COL(7) = True Then
      out_STD_TIME = SASDGetValue(gSaSc, rcode, "STD_TIME")
   End If
      
   If COL(8) = True Then
      out_EQ_TYPE_CODE = SASDGetValue(gSaSc, rcode, "EQ_TYPE_CODE")
   End If

   If COL(9) = True Then
      out_EQ_TYPE_NAME = SASDGetValue(gSaSc, rcode, "EQ_TYPE_NAME")
   End If

   If COL(10) = True Then
      out_RENT_GROUP_CODE = SASDGetValue(gSaSc, rcode, "RENT_GROUP_CODE")
   End If
   
   If COL(11) = True Then
      out_RENT_GROUP_NAME = SASDGetValue(gSaSc, rcode, "RENT_GROUP_NAME")
   End If
      
   If COL(12) = True Then
      out_RATE_DOH_FLAG = SASDGetValue(gSaSc, rcode, "RATE_DOH_FLAG")
   End If
      
   If COL(13) = True Then
      out_RATE_BOOK_TYPE = SASDGetValue(gSaSc, rcode, "RATE_BOOK_TYPE")
   End If
      
   If COL(14) = True Then
      out_RENT_TYPE_CODE = SASDGetValue(gSaSc, rcode, "RENT_TYPE_CODE")
   End If
      
   If COL(15) = True Then
      out_RATE_STEP = SASDGetValue(gSaSc, rcode, "MONTH_RATE_STEP")
      out_RATE01_AMT = SASDGetValue(gSaSc, rcode, "STEP_01")
      out_RATE02_AMT = SASDGetValue(gSaSc, rcode, "STEP_02")
      out_RATE03_AMT = SASDGetValue(gSaSc, rcode, "STEP_03")
      out_RATE04_AMT = SASDGetValue(gSaSc, rcode, "STEP_04")
      out_RATE05_AMT = SASDGetValue(gSaSc, rcode, "STEP_05")
      out_RATE06_AMT = SASDGetValue(gSaSc, rcode, "STEP_06")
      out_RATE07_AMT = SASDGetValue(gSaSc, rcode, "STEP_07")
      out_RATE08_AMT = SASDGetValue(gSaSc, rcode, "STEP_08")
      out_RATE09_AMT = SASDGetValue(gSaSc, rcode, "STEP_09")
      out_RATE10_AMT = SASDGetValue(gSaSc, rcode, "STEP_10")
      out_RATE11_AMT = SASDGetValue(gSaSc, rcode, "STEP_11")
      out_RATE12_AMT = SASDGetValue(gSaSc, rcode, "STEP_12")
      out_RATE13_AMT = SASDGetValue(gSaSc, rcode, "STEP_13")
      out_RATE14_AMT = SASDGetValue(gSaSc, rcode, "STEP_14")
      out_RATE15_AMT = SASDGetValue(gSaSc, rcode, "STEP_15")
      out_RATE16_AMT = SASDGetValue(gSaSc, rcode, "STEP_16")
      out_RATE17_AMT = SASDGetValue(gSaSc, rcode, "STEP_17")
      out_RATE18_AMT = SASDGetValue(gSaSc, rcode, "STEP_18")
      out_RATE19_AMT = SASDGetValue(gSaSc, rcode, "STEP_19")
      out_RATE20_AMT = SASDGetValue(gSaSc, rcode, "STEP_20")
   End If
   
   lng_DOH_NO = 1
   lng_EQ_NUM = 1
   lng_LICENSE_NUM = 1
   lng_ORG_FULLCODE = 1
   lng_ORG_NAME = 1
   lng_EQ_STATUS_NAME = 1
   lng_EQ_STATUS_DATE = 1
   lng_COST = 1
   lng_ECO_LIFE_DOH = 1
   lng_MIN_HOUR = 1
   lng_MAX_HOUR = 1
   lng_STD_TIME = 1
   lng_EQ_TYPE_CODE = 1
   lng_EQ_TYPE_NAME = 1
   lng_RENT_GROUP_CODE = 1
   lng_RENT_GROUP_NAME = 1
   lng_RATE_DOH_FLAG = 1
   lng_RATE_BOOK_TYPE = 1
   lng_RENT_TYPE_CODE = 1
   lng_RATE01_AMT = 1
   lng_RATE02_AMT = 1
   lng_RATE03_AMT = 1
   lng_RATE04_AMT = 1
   lng_RATE05_AMT = 1
   lng_RATE06_AMT = 1
   lng_RATE07_AMT = 1
   lng_RATE08_AMT = 1
   lng_RATE09_AMT = 1
   lng_RATE10_AMT = 1
   lng_RATE11_AMT = 1
   lng_RATE12_AMT = 1
   lng_RATE13_AMT = 1
   lng_RATE14_AMT = 1
   lng_RATE15_AMT = 1
   lng_RATE16_AMT = 1
   lng_RATE17_AMT = 1
   lng_RATE18_AMT = 1
   lng_RATE19_AMT = 1
   lng_RATE20_AMT = 1
   lng_RATE_STEP = 1

   Dim inx As Long
   Dim rentRate As String
   For i = 0 To Rowcount - 1
      inx = 0
      
      pData(inx) = i + 1
      inx = inx + 1

      pData(inx) = Format_Machine(Trim$(GetParam(out_DOH_NO, lng_DOH_NO, blnEOF)))
      inx = inx + 1
      
      pData(inx) = Format_DohId(Trim$(GetParam(out_EQ_NUM, lng_EQ_NUM, blnEOF)))
      inx = inx + 1
      
      pData(inx) = Trim$(GetParam(out_LICENSE_NUM, lng_LICENSE_NUM, blnEOF))
      inx = inx + 1

      If COL(0) = True Then
         pData(inx) = Format_Org(Trim$(GetParam(out_ORG_FULLCODE, lng_ORG_FULLCODE, blnEOF)))
         inx = inx + 1
      End If
      
      If COL(1) = True Then
         pData(inx) = Trim$(GetParam(out_ORG_NAME, lng_ORG_NAME, blnEOF))
         inx = inx + 1
      End If
      
      If COL(2) = True Then
         pData(inx) = Trim$(GetParam(out_EQ_STATUS_NAME, lng_EQ_STATUS_NAME, blnEOF))
         inx = inx + 1
      End If
      
      If COL(3) = True Then
         pData(inx) = modDate.ThaiDate(Trim$(GetParam(out_EQ_STATUS_DATE, lng_EQ_STATUS_DATE, blnEOF)))
         inx = inx + 1
      End If
      
      If COL(4) = True Then
         pData(inx) = Format_Number(Trim$(GetParam(out_COST, lng_COST, blnEOF)))
         inx = inx + 1
      End If
      
      If COL(5) = True Then
         pData(inx) = Trim$(GetParam(out_ECO_LIFE_DOH, lng_ECO_LIFE_DOH, blnEOF))
         inx = inx + 1
      End If
      
      If COL(6) = True Then
         Dim Min As String
         Dim max As String
         Min = Trim$(GetParam(out_MIN_HOUR, lng_MIN_HOUR, blnEOF))
         max = Trim$(GetParam(out_MAX_HOUR, lng_MAX_HOUR, blnEOF))
      
         If max <> "0" And max <> "" Then
            pData(inx) = Min & " - " & max
         Else
            pData(inx) = Min
         End If
      
         inx = inx + 1
      End If
      
      If COL(7) = True Then
         pData(inx) = Trim$(GetParam(out_STD_TIME, lng_STD_TIME, blnEOF))
         inx = inx + 1
      End If
      
      If COL(8) = True Then
         pData(inx) = Trim$(GetParam(out_EQ_TYPE_CODE, lng_EQ_TYPE_CODE, blnEOF))
         inx = inx + 1
      End If

      If COL(9) = True Then
         pData(inx) = Trim$(GetParam(out_EQ_TYPE_NAME, lng_EQ_TYPE_NAME, blnEOF))
         inx = inx + 1
      End If

      If COL(10) = True Then
         pData(inx) = Trim$(GetParam(out_RENT_GROUP_CODE, lng_RENT_GROUP_CODE, blnEOF))
         inx = inx + 1
      End If
   
      If COL(11) = True Then
         pData(inx) = Trim$(GetParam(out_RENT_GROUP_NAME, lng_RENT_GROUP_NAME, blnEOF))
         inx = inx + 1
      End If
      
      If COL(12) = True Then
         pData(inx) = Trim$(GetParam(out_RATE_DOH_FLAG, lng_RATE_DOH_FLAG, blnEOF))
         inx = inx + 1
      End If
      
      If COL(13) = True Then
         pData(inx) = Trim$(GetParam(out_RATE_BOOK_TYPE, lng_RATE_BOOK_TYPE, blnEOF))
         inx = inx + 1
      End If
      
      If COL(14) = True Then
         pData(inx) = Trim$(GetParam(out_RENT_TYPE_CODE, lng_RENT_TYPE_CODE, blnEOF))
         inx = inx + 1
      End If
      
      If COL(15) = True Then
         pData(inx) = Trim$(GetParam(out_RATE_STEP, lng_RATE_STEP, blnEOF))
         inx = inx + 1
         
         rentRate = GetParam(out_RATE01_AMT, lng_RATE01_AMT, blnEOF)
         If rentRate <> "" Then
            pData(inx) = Format_Number(rentRate)
         Else
            pData(inx) = rentRate
         End If
         inx = inx + 1
         
         rentRate = GetParam(out_RATE02_AMT, lng_RATE02_AMT, blnEOF)
         If rentRate <> "" Then
            pData(inx) = Format_Number(rentRate)
         Else
            pData(inx) = rentRate
         End If
         inx = inx + 1
                  
         rentRate = GetParam(out_RATE03_AMT, lng_RATE03_AMT, blnEOF)
         If rentRate <> "" Then
            pData(inx) = Format_Number(rentRate)
         Else
            pData(inx) = rentRate
         End If
         inx = inx + 1
         
         rentRate = GetParam(out_RATE04_AMT, lng_RATE04_AMT, blnEOF)
         If rentRate <> "" Then
            pData(inx) = Format_Number(rentRate)
         Else
            pData(inx) = rentRate
         End If
         inx = inx + 1
         
         rentRate = GetParam(out_RATE05_AMT, lng_RATE05_AMT, blnEOF)
         If rentRate <> "" Then
            pData(inx) = Format_Number(rentRate)
         Else
            pData(inx) = rentRate
         End If
         inx = inx + 1
         
         rentRate = GetParam(out_RATE06_AMT, lng_RATE06_AMT, blnEOF)
         If rentRate <> "" Then
            pData(inx) = Format_Number(rentRate)
         Else
            pData(inx) = rentRate
         End If
         inx = inx + 1
         
         rentRate = GetParam(out_RATE07_AMT, lng_RATE07_AMT, blnEOF)
         If rentRate <> "" Then
            pData(inx) = Format_Number(rentRate)
         Else
            pData(inx) = rentRate
         End If
         inx = inx + 1
         
         rentRate = GetParam(out_RATE08_AMT, lng_RATE08_AMT, blnEOF)
         If rentRate <> "" Then
            pData(inx) = Format_Number(rentRate)
         Else
            pData(inx) = rentRate
         End If
         inx = inx + 1
         
         rentRate = GetParam(out_RATE09_AMT, lng_RATE09_AMT, blnEOF)
         If rentRate <> "" Then
            pData(inx) = Format_Number(rentRate)
         Else
            pData(inx) = rentRate
         End If
         inx = inx + 1
         
         rentRate = GetParam(out_RATE10_AMT, lng_RATE10_AMT, blnEOF)
         If rentRate <> "" Then
            pData(inx) = Format_Number(rentRate)
         Else
            pData(inx) = rentRate
         End If
         inx = inx + 1
         
         rentRate = GetParam(out_RATE11_AMT, lng_RATE11_AMT, blnEOF)
         If rentRate <> "" Then
            pData(inx) = Format_Number(rentRate)
         Else
            pData(inx) = rentRate
         End If
         inx = inx + 1
         
         rentRate = GetParam(out_RATE12_AMT, lng_RATE12_AMT, blnEOF)
         If rentRate <> "" Then
            pData(inx) = Format_Number(rentRate)
         Else
            pData(inx) = rentRate
         End If
         inx = inx + 1
         
         rentRate = GetParam(out_RATE13_AMT, lng_RATE13_AMT, blnEOF)
         If rentRate <> "" Then
            pData(inx) = Format_Number(rentRate)
         Else
            pData(inx) = rentRate
         End If
         inx = inx + 1
         
         rentRate = GetParam(out_RATE14_AMT, lng_RATE14_AMT, blnEOF)
         If rentRate <> "" Then
            pData(inx) = Format_Number(rentRate)
         Else
            pData(inx) = rentRate
         End If
         inx = inx + 1
         
         rentRate = GetParam(out_RATE15_AMT, lng_RATE15_AMT, blnEOF)
         If rentRate <> "" Then
            pData(inx) = Format_Number(rentRate)
         Else
            pData(inx) = rentRate
         End If
         inx = inx + 1
         
         rentRate = GetParam(out_RATE16_AMT, lng_RATE16_AMT, blnEOF)
         If rentRate <> "" Then
            pData(inx) = Format_Number(rentRate)
         Else
            pData(inx) = rentRate
         End If
         inx = inx + 1
         
         rentRate = GetParam(out_RATE17_AMT, lng_RATE17_AMT, blnEOF)
         If rentRate <> "" Then
            pData(inx) = Format_Number(rentRate)
         Else
            pData(inx) = rentRate
         End If
         inx = inx + 1
         
         rentRate = GetParam(out_RATE18_AMT, lng_RATE18_AMT, blnEOF)
         If rentRate <> "" Then
            pData(inx) = Format_Number(rentRate)
         Else
            pData(inx) = rentRate
         End If
         inx = inx + 1
         
         rentRate = GetParam(out_RATE19_AMT, lng_RATE19_AMT, blnEOF)
         If rentRate <> "" Then
            pData(inx) = Format_Number(rentRate)
         Else
            pData(inx) = rentRate
         End If
         inx = inx + 1
         
         rentRate = GetParam(out_RATE20_AMT, lng_RATE20_AMT, blnEOF)
         If rentRate <> "" Then
            pData(inx) = Format_Number(rentRate)
         Else
            pData(inx) = rentRate
         End If
         inx = inx + 1
         
      End If

      mCArray.Add pData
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

Private Sub SelectFile()
On Error GoTo ErrHandle

   Dim PathName As String

   cmdDialog.FileName = ""
   cmdDialog.DialogTitle = "ระบุชื่อ File"
   cmdDialog.InitDir = gAppPathReport
   cmdDialog.DefaultExt = "csv"
   cmdDialog.Flags = cdlOFNOverwritePrompt
   cmdDialog.Filter = FilterPic
   cmdDialog.FilterIndex = 1
   cmdDialog.ShowSave
   PathName = cmdDialog.FileName

   If PathName = "" Then
      txtToFile.Text = ""
      chkToFile.value = Unchecked
      cmdToFile.enabled = False
      GoTo BEFORE_EXIT
   Else
      txtToFile.Text = PathName
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectFile")
   Err.Raise gErrhandler.LastErrNo, "SelectFile", gErrhandler.LastErrMsg
End Sub

'================================== EVENT ======================================
Private Sub Form_Activate()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   frmMain.cStatusBar1.FormNo = SCREEN_ID
   frmMain.lblScreenName.Caption = TITLE_NAME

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

   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   Set mCArray_EquipStatus = New CgrdArray
   
   Call InitForm_Style(Me, True, True)
   Call initGrid
   Call LoadDataSort
   Call LoadDataEquipStatus
   
   cboStatus.Clear
   cboStatus.AddItem "ทั้งหมด"
   cboStatus.AddItem "ที่มีอยู่"
   cboStatus.AddItem "จำหน่ายแล้ว"
   cboStatus.listindex = 0
   
   mskNum_id.Mask = GetDohMask()
   
   mskOrgid_from.Text = Format_OrgAddress(gUser.ORG_FULLCODE)
   txtOrgName_From.Text = gUser.org_name
   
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

   Set mLock = Nothing
   Set mCGridEx = Nothing
   Set mCArray = Nothing
   Set mCArray = Nothing
   Set mCArray_EquipStatus = Nothing
   Set frmEMSS159 = Nothing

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

'======================================= BUTTON ================================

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

Private Sub cmdClear_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim i As Long
   For i = 0 To 15
      COL(i) = False
   Next i
   
   Call ClearField
   Call initGrid
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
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

   Screen.MousePointer = vbHourglass

   If Not ValidateData Then
      mCArray.Clear
      mCGridEx.Rebind
      GoTo BEFORE_EXIT:
   End If

   If Not LoadData Then
      mCArray.Clear
      mCGridEx.Rebind
      cmdPrint.enabled = False
      cmdToFile.enabled = False
      chkToFile.value = False
      txtToFile.Text = ""
      txtToFile.Locked = True
      Frame3.enabled = False
   Else
      cmdPrint.enabled = True
      cmdToFile.enabled = False
      chkToFile.value = False
      txtToFile.Text = ""
      txtToFile.Locked = True
      Frame3.enabled = True
      mLock.UnlockUI
      grdData.SetFocus
   End If

BEFORE_EXIT:
   Screen.MousePointer = vbDefault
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

'======================================= LOOKUP ================================

Private Sub cmdSelectColumn_Click()
On Error GoTo ErrHandle
Dim i As Long
Dim totCol As Integer
      
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If gCurrBudgetEquipType = "F" Then
      totCol = 15
   Else
      totCol = 11
   End If
   
   Dim frm As frmEMSS160
   Set frm = New frmEMSS160
   For i = 0 To totCol
      If COL(i) = True Then frm.SelectColumn = i
   Next i
   Load frm
   frm.Show vbModal

   If Not frm.SelectCancel Then
      For i = 0 To totCol
         COL(i) = frm.GetColumn(i)
      Next i
      Call initGrid
   End If

   Unload frm
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSelectColumn_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskNum_id_Change()
On Error GoTo ErrHandle

   mCArray.Clear
   mCGridEx.Rebind
   cmdPrint.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskNum_id_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskNum_id_GotFocus()
On Error GoTo ErrHandle

   If mskNum_id.Text <> gConstMachineFormat9 Or mskNum_id.Text <> gConstMachineFormat8 Then Call SetHighLightMaskEdBox(mskNum_id)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskNum_Id_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDohNo_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Screen.MousePointer = vbHourglass

   Dim frm As frmEMSS128
   Set frm = New frmEMSS128

   Load frm
   frm.Show vbModal

   If Not frm.SelectCancel Then
      mskNum_id.Text = frm.DOH_NO
      DOHID = frm.DOH_ID
   End If

   Unload frm
   Screen.MousePointer = vbDefault

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDohNo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrgid_from_Change()
On Error GoTo ErrHandle

   txtOrgName_From.Text = ""
   mCArray.Clear
   mCGridEx.Rebind
   cmdPrint.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskOrgid_from_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgid_from_GotFocus()
On Error GoTo ErrHandle

   If Trim$(mskOrgid_from.Text) <> gConstOrgFormat Then Call SetHighLightMaskEdBox(mskOrgid_from)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgId_From_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrgid_from_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = 13 Then
      If mskOrgid_from = gConstOrgFormat Then
         GoTo BEFORE_EXIT
      End If
      If Not Validate_Org(mskOrgid_from, , "หน่วยงานต้นสังกัดเริ่มต้น") Then mLock.UnlockUI: mskOrgid_from.SetFocus: GoTo BEFORE_EXIT
      If Not LoadDataOrg(mskOrgid_from, txtOrgName_From, "หน่วยงานต้นสังกัดเริ่มต้น") Then mLock.UnlockUI: mskOrgid_from.SetFocus: GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskOrgid_from_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrgid_From_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call MycmdOrg_idClick(mskOrgid_from, txtOrgName_From)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrgid_From_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrgid_To_Change()
On Error GoTo ErrHandle

   txtOrgName_To.Text = ""
   mCArray.Clear
   mCGridEx.Rebind
   cmdPrint.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskOrgid_To_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrgid_To_GotFocus()
On Error GoTo ErrHandle

   If Trim$(mskOrgid_To.Text) <> gConstOrgFormat Then Call SetHighLightMaskEdBox(mskOrgid_To)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgId_To_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrgid_To_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = 13 Then
      If mskOrgid_To = gConstOrgFormat Then
         GoTo BEFORE_EXIT
      End If
      If Not Validate_Org(mskOrgid_To, , "หน่วยงานต้นสังกัดสิ้นสุด") Then mLock.UnlockUI: mskOrgid_To.SetFocus: GoTo BEFORE_EXIT
      If Not LoadDataOrg(mskOrgid_To, txtOrgName_To, "หน่วยงานต้นสังกัดสิ้นสุด") Then mLock.UnlockUI: mskOrgid_To.SetFocus: GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskOrgid_To_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrgid_To_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call MycmdOrg_idClick(mskOrgid_To, txtOrgName_To)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrgid_To_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEngid_From_Change()
On Error GoTo ErrHandle

   txtEngName_from.Text = ""
   mCArray.Clear
   mCGridEx.Rebind
   cmdPrint.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEngId_From_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEngid_From_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtEngId_From)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEngId_From_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEngid_From_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = "13" Then
      If Trim$(txtEngId_From.Text) = "" Then
         GoTo BEFORE_EXIT
      End If
      If Not ValidateEng_id(txtEngId_From, txtEngName_from, "รหัสเครื่องจักรเริ่มต้น") Then GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEngid_From_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdIn_id_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS129
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Screen.MousePointer = vbHourglass
   Set frm = New frmEMSS129
   Load frm
   If Not frm.LoadFormCancel Then
      frm.Show vbModal
      If Not frm.SelectCancel Then
         txtEngId_From.Text = frm.gId
         txtEngName_from.Text = frm.gDesc
      End If
      Unload frm
   Else
      Unload frm
   End If

BEFORE_EXIT:
   Screen.MousePointer = vbDefault
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdIn_id_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEngid_To_Change()
On Error GoTo ErrHandle

   txtEngName_to.Text = ""
   mCArray.Clear
   mCGridEx.Rebind
   cmdPrint.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEngId_To_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEngid_To_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtEngId_To)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEngId_To_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEngid_To_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = "13" Then
      If Trim$(txtEngId_To.Text) = "" Then
         GoTo BEFORE_EXIT
      End If
      If Not ValidateEng_id(txtEngId_To, txtEngName_to, "รหัสเครื่องจักรสิ้นสุด") Then GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEngid_To_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdIn_id_to_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS129
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Screen.MousePointer = vbHourglass
   Set frm = New frmEMSS129
   Load frm
   If Not frm.LoadFormCancel Then
      frm.Show vbModal
      If Not frm.SelectCancel Then
         txtEngId_To.Text = frm.gId
         txtEngName_to.Text = frm.gDesc
      End If
      Unload frm
   Else
      Unload frm
   End If

BEFORE_EXIT:
   Screen.MousePointer = vbDefault
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdIn_id_to_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboEquipStatus_Change()
On Error GoTo ErrHandle

   mCArray.Clear
   mCGridEx.Rebind
   cmdPrint.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboEquipStatus_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboEquipStatus_Click()
On Error GoTo ErrHandle

   mCArray.Clear
   mCGridEx.Rebind
   cmdPrint.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboEquipStatus_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboStatus_Click()
On Error GoTo ErrHandle

   mCArray.Clear
   mCGridEx.Rebind
   cmdPrint.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboStatus_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboSort_Change()
On Error GoTo ErrHandle

   mCArray.Clear
   mCGridEx.Rebind
   cmdPrint.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboSort_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboSort_Click()
On Error GoTo ErrHandle

   mCArray.Clear
   mCGridEx.Rebind
   cmdPrint.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboSort_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_From_Change()
On Error GoTo ErrHandle

   mCArray.Clear
   mCGridEx.Rebind
   cmdPrint.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_From_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_To_Change()
On Error GoTo ErrHandle

   mCArray.Clear
   mCGridEx.Rebind
   cmdPrint.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_To_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'======================================= FILE ================================

Private Sub cmdToFile_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not SelectFileDialog(cmdDialog, txtToFile) Then
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdToFile_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkToFile_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   If chkToFile.value = checked Then
      cmdToFile.enabled = True
      txtToFile.Locked = False
      txtToFile.Text = gAppPathReport & SCREEN_ID & ".csv"
   Else
      cmdToFile.enabled = False
      txtToFile.Text = ""
      txtToFile.Locked = True
   End If
   

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkToFile_Click")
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

'   If chkToFile.value Then
'
'      Dim FileName As String
'      FileName = Trim$(txtToFile.Text)
'
'      If Not ExportFile.ExportFile(FileName, ColumnName, mCArray) Then GoTo BEFORE_EXIT
'      MsgBox "นำลงไฟล์เรียบร้อยแล้ว", vbOKOnly, MSG_TITLE_INFORMATION
'
'   End If
   

   Dim FileName As String
   If Not ValidateFileName(Trim$(txtToFile.Text)) Then
      GoTo BEFORE_EXIT
   End If
   FileName = Trim$(txtToFile.Text)
   If Not ExportFile.ExportFile(FileName, ColumnName, mCArray) Then GoTo BEFORE_EXIT
   MsgBox "นำลงไฟล์เรียบร้อยแล้ว", vbOKOnly, MSG_TITLE_INFORMATION
   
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
