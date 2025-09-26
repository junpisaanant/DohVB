VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form frmACCS192 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7260
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11865
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7260
   ScaleWidth      =   11865
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame fraToFile 
      BackColor       =   &H00FFFFFF&
      Height          =   560
      Left            =   1470
      TabIndex        =   11
      Top             =   6500
      Width           =   6735
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File"
         Height          =   255
         Left            =   120
         TabIndex        =   13
         Top             =   180
         Width           =   1005
      End
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Height          =   315
         Left            =   6210
         TabIndex        =   12
         TabStop         =   0   'False
         Top             =   150
         Width           =   375
      End
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1170
         TabIndex        =   14
         Top             =   150
         Width           =   5010
         _ExtentX        =   8837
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
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10500
      TabIndex        =   10
      Top             =   6593
      Width           =   1215
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   0
      TabIndex        =   9
      Top             =   6593
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6500
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11715
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   1880
         Left            =   90
         TabIndex        =   1
         Top             =   150
         Width           =   11500
         Begin VB.CommandButton cmdCalen 
            Height          =   315
            Index           =   2
            Left            =   2970
            Style           =   1  'Graphical
            TabIndex        =   34
            Top             =   1440
            Width           =   375
         End
         Begin VB.CommandButton cmdCalen 
            Height          =   315
            Index           =   3
            Left            =   5275
            Style           =   1  'Graphical
            TabIndex        =   33
            Top             =   1440
            Width           =   375
         End
         Begin VB.CommandButton cmdCalen 
            Height          =   315
            Index           =   0
            Left            =   2970
            Style           =   1  'Graphical
            TabIndex        =   28
            Top             =   1080
            Width           =   375
         End
         Begin VB.CommandButton cmdCalen 
            Height          =   315
            Index           =   1
            Left            =   5275
            Style           =   1  'Graphical
            TabIndex        =   27
            Top             =   1080
            Width           =   375
         End
         Begin VB.ComboBox cboStatus 
            Height          =   315
            Left            =   6960
            Style           =   2  'Dropdown List
            TabIndex        =   25
            Top             =   1440
            Width           =   1545
         End
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   315
            Index           =   1
            Left            =   2550
            TabIndex        =   18
            TabStop         =   0   'False
            Top             =   720
            Width           =   375
         End
         Begin VB.ComboBox cboBankType 
            Height          =   315
            Left            =   6960
            Style           =   2  'Dropdown List
            TabIndex        =   15
            Top             =   360
            Width           =   3000
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   10140
            TabIndex        =   4
            Top             =   680
            Width           =   1215
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   10140
            TabIndex        =   3
            Top             =   270
            Width           =   1215
         End
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   315
            Index           =   0
            Left            =   2550
            TabIndex        =   2
            TabStop         =   0   'False
            Top             =   360
            Width           =   375
         End
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Index           =   0
            Left            =   2955
            TabIndex        =   5
            TabStop         =   0   'False
            Top             =   360
            Width           =   2800
            _ExtentX        =   4948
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
         Begin MSMask.MaskEdBox mskOrg 
            Height          =   315
            Index           =   0
            Left            =   1800
            TabIndex        =   6
            Top             =   360
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Index           =   1
            Left            =   2955
            TabIndex        =   19
            TabStop         =   0   'False
            Top             =   720
            Width           =   2800
            _ExtentX        =   4948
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
         Begin MSMask.MaskEdBox mskOrg 
            Height          =   315
            Index           =   1
            Left            =   1800
            TabIndex        =   20
            Top             =   720
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskAccountCode 
            Height          =   315
            Left            =   6960
            TabIndex        =   21
            Top             =   1080
            Width           =   1545
            _ExtentX        =   2725
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   12
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtAccountName 
            Height          =   315
            Left            =   6960
            TabIndex        =   23
            Top             =   720
            Width           =   3000
            _ExtentX        =   5292
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
            MaxLength       =   150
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
            Height          =   315
            Index           =   0
            Left            =   1800
            TabIndex        =   29
            Top             =   1080
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   1
            Left            =   4125
            TabIndex        =   30
            Top             =   1080
            Width           =   1140
            _ExtentX        =   2011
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
            Left            =   1800
            TabIndex        =   35
            Top             =   1440
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   3
            Left            =   4125
            TabIndex        =   36
            Top             =   1440
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin VB.Label lblSysDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่นำเข้าข้อมูล"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   585
            TabIndex        =   38
            Top             =   1500
            Width           =   1125
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3860
            TabIndex        =   37
            Top             =   1500
            Width           =   180
         End
         Begin VB.Label lblDocDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ผ่านรายการ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   555
            TabIndex        =   32
            Top             =   1140
            Width           =   1155
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3860
            TabIndex        =   31
            Top             =   1140
            Width           =   180
         End
         Begin VB.Label lblStatus 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "สถานะบัญชี"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6060
            TabIndex        =   26
            Top             =   1500
            Width           =   810
         End
         Begin VB.Label lblAccountName 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อบัญชี"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6330
            TabIndex        =   24
            Top             =   780
            Width           =   540
         End
         Begin VB.Label lblAccount_Code 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่บัญชี"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6165
            TabIndex        =   22
            Top             =   1140
            Width           =   705
         End
         Begin VB.Label lblOrgTo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1530
            TabIndex        =   17
            Top             =   780
            Width           =   180
         End
         Begin VB.Label lblAccountType 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ประเภทบัญชี"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5970
            TabIndex        =   16
            Top             =   420
            Width           =   900
         End
         Begin VB.Label lblOrgFr 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หน่วยงานเจ้าของบัญชี"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   180
            TabIndex        =   7
            Top             =   420
            Width           =   1530
         End
      End
      Begin GridEX20.GridEX grdEX 
         Height          =   4340
         Left            =   90
         TabIndex        =   8
         Top             =   2050
         Width           =   11505
         _ExtentX        =   20294
         _ExtentY        =   7646
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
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
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmACCS192.frx":0000
         FormatStyle(2)  =   "frmACCS192.frx":015C
         FormatStyle(3)  =   "frmACCS192.frx":020C
         FormatStyle(4)  =   "frmACCS192.frx":02C0
         FormatStyle(5)  =   "frmACCS192.frx":0398
         FormatStyle(6)  =   "frmACCS192.frx":0450
         ImageCount      =   0
         PrinterProperties=   "frmACCS192.frx":0530
      End
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   8280
      Top             =   6540
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
End
Attribute VB_Name = "frmACCS192"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI

Private Const MODULE_NAME = "frmACCS192"
Private Const SCREEN_ID = "ACCS192"
Private Const TITLE_NAME = "สืบค้นข้อมูลความเคลื่อนไหวบัญชีเงินฝาก (ในระบบ)"
Private mErrCode As Long

Private EXP As clsExpense

Private SCREEN_NO As String
Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private mCArray_BankType As CgrdArray
Private mCArray_Status As CgrdArray

Private mCondition As String
Dim blnEOF As Boolean

Dim tmSum As Double
Private iMode As Enum_ScrMode

Private Enum COL
   C_ORG_FULLCODE = 0
   C_ORG_NAME
   C_BOOK_BANK_NO
   C_BOOK_BANK_NAME
   C_BOOK_BANK_TYPE_DESC
   C_TRANS_DATE
   C_DESCRIPTION
   C_REF_DOC_NO
   C_GF15_NO
   C_GF15_CENTER_NO
   C_GF16_NO
   C_BANK_AMT
   C_BALANCE_AMT
   C_USABLE_AMT
   C_STATUS_DESC
   C_CREATE_DATETIME
   C_CREATE_USER
   C_HIS_ID
   C_BOOK_BANK_ID
   C_CHEQUE_AMT
   C_BOOK_BANK_TYPE
   c_status
   C_COUNT
End Enum

Private Enum COL_COMBO
   c_status = 0
   C_NAME
   count
End Enum

Private Sub SetLocalMode(ScrMode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case ScrMode
      Case Initial
         grdEX.Enabled = False
         cmdPrint.Enabled = False
         chkToFile.value = UNCHECKED
         chkToFile.Enabled = False
         txtToFile.text = ""
         txtToFile.Locked = True
         cmdToFile.Enabled = False
         
      Case Ready
         grdEX.Enabled = True
         cmdPrint.Enabled = True
         chkToFile.Enabled = True
         
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub ClearResult()
On Error GoTo ErrHandle

   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   SetLocalMode Initial
   
   mCondition = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearResult")
   Err.Raise gErrhandler.LastErrNo, "ClearResult", gErrhandler.LastErrMsg
End Sub

Private Sub Init_Grid()
On Error GoTo ErrHandle

Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Dim fmtCon As JSFmtCondition

Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdEX, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสหน่วยงาน", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยงาน", 7, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่บัญชี", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อบัญชี", 10, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทบัญชี", 8, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ผ่านรายการ", 6, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายละเอียด", 12, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เอกสารอ้างอิง", 6, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ GF15", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ GF15 (ส่วนกลาง)", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ GF16", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน เข้า/ออก", 9, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยอดคงเหลือ", 8, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยอดคงเหลือที่สามารถใช้ได้", 9, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะบัญชี", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่นำเข้าข้อมูล", 6, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้นำเข้าข้อมูล", 5, jgexAlignLeft)
   
   m_TotalWidth = 50
   Call CrateGrid(grdEX, m_GXColumns, m_TotalWidth, 1000)
   Call mCArray.init(COL.C_COUNT)
   Call mCGridEX.InitObject(grdEX, mCArray, , False)
   
   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True

   Set fmtCon = grdEX.FmtConditions.Add(C_TRANS_DATE + 1, jgexEqual, "")
   fmtCon.FormatStyle.BackColor = &HC0E0FF
   fmtCon.FormatStyle.FontBold = True
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
   
   txtAccountName.text = ""
   mskAccountCode.text = ""
   cboBankType.listindex = 0
   cboStatus.listindex = 0
   
   mskOrg(0).text = Format_Org(gUser.ORG_FULLCODE)
   mskOrg(0).tag = gUser.ORG_ID
   txtOrgName(0).text = gUser.Org_Name
   mskDate(0).text = gConstMskDate
   mskDate(1).text = gConstMskDate
   mskDate(2).text = gConstMskDate
   mskDate(3).text = gConstMskDate
      
   If gUser.ORG_CENTER = "Y" Then
      mskOrg(1).text = gConstOrgFormat
      mskOrg(1).tag = ""
      txtOrgName(1).text = ""
      mskOrg(0).Enabled = True
      mskOrg(1).Enabled = True
      cmdOrg(0).Enabled = True
      cmdOrg(1).Enabled = True
   Else
      mskOrg(1).text = Format_Org(gUser.ORG_FULLCODE)
      mskOrg(1).tag = gUser.ORG_ID
      txtOrgName(1).text = gUser.Org_Name
      mskOrg(0).Enabled = False
      mskOrg(1).Enabled = False
      cmdOrg(0).Enabled = False
      cmdOrg(1).Enabled = False
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle

   iMode = Initial
   If grdEX.Rowcount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   Call setModePrint(iMode)
   
   mCondition = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Function Validate() As Boolean
On Error GoTo ErrHandle

Validate = False
Dim eERR As Enum_ErrorType
Dim mAccountCode As String

  'หน่วยงานเจ้าของบัญชี
  If mskOrg(0).text <> gConstOrgFormat And mskOrg(1).text = gConstOrgFormat Then mskOrg(1).text = mskOrg(0).text
       
  If Not AccValidate_Org_FromTo_Ex(mskOrg(0), txtOrgName(0), mskOrg(1), txtOrgName(1), lblOrgFr.Caption, lblOrgFr.Caption & " ถึง", True, False, eERR) Then
        mLock.UnlockUI
        If eERR = ERR_TYPE_FROM Then
           If mskOrg(0).Visible And mskOrg(0).Enabled Then
              mskOrg(0).SetFocus
           End If
        Else
           If mskOrg(1).Visible And mskOrg(1).Enabled Then
              mskOrg(1).SetFocus
           End If
        End If
        GoTo BEFORE_EXIT
  End If
     
    'วันที่ผ่านรายการ
   If Not AccValidate_Date_FromTo_Ex(mskDate(0), mskDate(1), lblDocDate.Caption, lblDocDate.Caption & " (ถึง) ", True) Then
      mLock.UnlockUI
      mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   'วันที่นำเข้าข้อมูล
   If Not AccValidate_Date_FromTo_Ex(mskDate(2), mskDate(3), lblSysDate.Caption, lblSysDate.Caption & " (ถึง) ", False) Then
      mLock.UnlockUI
      mskDate(2).SetFocus
      GoTo BEFORE_EXIT
   End If
   
  'เลขที่บัญชี
  If mskAccountCode.text <> "" Then
     mAccountCode = Trim$(Replace(Replace(mskAccountCode.text, "-", ""), "_", ""))
     If Len(mAccountCode) <> 10 And Len(mAccountCode) <> 12 Then
        Call GetResMsg(0, GetMsg(Invalid_Data, lblAccount_Code.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
        mLock.UnlockUI
        If mskAccountCode.Enabled Then mskAccountCode.SetFocus
        GoTo BEFORE_EXIT
     End If
  End If
   
Validate = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate")
   Err.Raise gErrhandler.LastErrNo, "Validate", gErrhandler.LastErrMsg
End Function

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long

Dim i As Long
Dim cls As clsPipeData
Dim pData(COL.C_COUNT) As String
Dim pDataSum(COL.C_COUNT) As String
         
Dim sOrgCodeFr As String
Dim sOrgCodeTo As String
Dim sTransDateFr As String
Dim sTransDateTo As String
Dim sCreateDateFr As String
Dim sCreateDateTo As String
Dim sBookBankType As String
Dim sBookBankName As String
Dim sBookBankNo As String
Dim sStatus As String

   LoadData = False

   mCArray.Clear
   
   Call SetPrintCondition
   
   sOrgCodeFr = Unformat_Org(mskOrg(0).text)
   sOrgCodeTo = Unformat_Org(mskOrg(1).text)
   sTransDateFr = Trim$(mskDate(0).text)
   sTransDateTo = Trim$(mskDate(1).text)
   sCreateDateFr = Trim$(mskDate(2).text)
   sCreateDateTo = Trim$(mskDate(3).text)
   sBookBankType = mCArray_BankType(cboBankType.listindex + 1, COL_COMBO.c_status)
   sBookBankName = Trim$(txtAccountName.text)
   sBookBankNo = Unformat_BookBankNo(Trim$(mskAccountCode.text))
   sStatus = mCArray_Status(cboStatus.listindex + 1, COL_COMBO.c_status)
      
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_FR", sOrgCodeFr) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_TO", sOrgCodeTo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TRANS_DATE_FR", DateDMY2YMD(sTransDateFr)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TRANS_DATE_TO", DateDMY2YMD(sTransDateTo)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CREATE_DATE_FR", DateDMY2YMD(sCreateDateFr)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CREATE_DATE_TO", DateDMY2YMD(sCreateDateTo)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BOOK_BANK_TYPE", sBookBankType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BOOK_BANK_NAME", sBookBankName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BOOK_BANK_NO", sBookBankNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STATUS", sStatus) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, "A1_SrhBankBalanceHis", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   Rowcount = val(SASDGetValue(gSaSc, rcode, row_count))
   Set cls = New clsPipeData
   Call cls.init(gSaSc, columnpipe, Rowcount, COL.C_COUNT, rcode)
   Call cls.SetValue(COL.C_ORG_FULLCODE, "ORG_FULLCODE")
   Call cls.SetValue(COL.C_ORG_NAME, "ORG_NAME")
   Call cls.SetValue(COL.C_BOOK_BANK_NO, "BOOK_BANK_NO")
   Call cls.SetValue(COL.C_BOOK_BANK_NAME, "BOOK_BANK_NAME")
   Call cls.SetValue(COL.C_BOOK_BANK_TYPE_DESC, "BOOK_BANK_TYPE_DESC")
   Call cls.SetValue(COL.C_TRANS_DATE, "TRANS_DATE")
   Call cls.SetValue(COL.C_DESCRIPTION, "DESCRIPTION")
   Call cls.SetValue(COL.C_REF_DOC_NO, "REF_DOC_NO")
   Call cls.SetValue(COL.C_GF15_NO, "GF15_NO")
   Call cls.SetValue(COL.C_GF15_CENTER_NO, "GF15_CENTER_NO")
   Call cls.SetValue(COL.C_GF16_NO, "GF16_NO")
   Call cls.SetValue(COL.C_BANK_AMT, "BANK_AMT")
   Call cls.SetValue(COL.C_BALANCE_AMT, "BALANCE_AMT")
   Call cls.SetValue(COL.C_USABLE_AMT, "USABLE_AMT")
   Call cls.SetValue(COL.C_STATUS_DESC, "STATUS_DESC")
   Call cls.SetValue(COL.C_CREATE_DATETIME, "CREATE_DATETIME")
   Call cls.SetValue(COL.C_CREATE_USER, "CREATE_USER")
   Call cls.SetValue(COL.C_HIS_ID, "HIS_ID")
   Call cls.SetValue(COL.C_BOOK_BANK_ID, "BOOK_BANK_ID")
   Call cls.SetValue(COL.C_CHEQUE_AMT, "CHEQUE_AMT")
   Call cls.SetValue(COL.C_BOOK_BANK_TYPE, "BOOK_BANK_TYPE")
   Call cls.SetValue(COL.c_status, "STATUS")

   Dim oldBookBankId As String
   Dim oldOrgFullCode As String
   Dim oldOrgName As String
   Dim oldBookBankNo As String
   Dim oldBookBankName As String
   Dim oldBookBankTypeDesc As String
   Dim oldTransDate As String
   Dim oldBalanceAmt As String
   Dim oldUsableAmt As String
   
   oldBookBankId = ""
   For i = 0 To Rowcount - 1

      pData(COL.C_BOOK_BANK_ID) = cls.GetValue(COL.C_BOOK_BANK_ID)
      
      If oldBookBankId <> pData(COL.C_BOOK_BANK_ID) And oldBookBankId <> "" Then
         pDataSum(COL.C_ORG_FULLCODE) = oldOrgFullCode
         pDataSum(COL.C_ORG_NAME) = oldOrgName
         pDataSum(COL.C_BOOK_BANK_NO) = oldBookBankNo
         pDataSum(COL.C_BOOK_BANK_NAME) = oldBookBankName
         pDataSum(COL.C_BOOK_BANK_TYPE_DESC) = oldBookBankTypeDesc
         pDataSum(COL.C_DESCRIPTION) = "สรุปยอด ณ วันที่ " & oldTransDate
         pDataSum(COL.C_BALANCE_AMT) = oldBalanceAmt
         pDataSum(COL.C_USABLE_AMT) = oldUsableAmt
          mCArray.Add pDataSum
      End If
      
         
      pData(COL.C_ORG_FULLCODE) = cls.GetValue(COL.C_ORG_FULLCODE)
      oldOrgFullCode = pData(COL.C_ORG_FULLCODE)
      
      pData(COL.C_ORG_NAME) = cls.GetValue(COL.C_ORG_NAME)
      oldOrgName = pData(COL.C_ORG_NAME)
      
      pData(COL.C_BOOK_BANK_NO) = Format_BookBankNo(cls.GetValue(COL.C_BOOK_BANK_NO))
      oldBookBankNo = pData(COL.C_BOOK_BANK_NO)
      
      pData(COL.C_BOOK_BANK_NAME) = cls.GetValue(COL.C_BOOK_BANK_NAME)
      oldBookBankName = pData(COL.C_BOOK_BANK_NAME)
      
      pData(COL.C_BOOK_BANK_TYPE_DESC) = cls.GetValue(COL.C_BOOK_BANK_TYPE_DESC)
      oldBookBankTypeDesc = pData(COL.C_BOOK_BANK_TYPE_DESC)
      
      pData(COL.C_TRANS_DATE) = ThaiDate(cls.GetValue(COL.C_TRANS_DATE))
      oldTransDate = pData(COL.C_TRANS_DATE)
      
      pData(COL.C_DESCRIPTION) = cls.GetValue(COL.C_DESCRIPTION)
      pData(COL.C_REF_DOC_NO) = cls.GetValue(COL.C_REF_DOC_NO)
      pData(COL.C_GF15_NO) = cls.GetValue(COL.C_GF15_NO)
      pData(COL.C_GF15_CENTER_NO) = cls.GetValue(COL.C_GF15_CENTER_NO)
      pData(COL.C_GF16_NO) = cls.GetValue(COL.C_GF16_NO)
      pData(COL.C_BANK_AMT) = Format_Money(cls.GetValue(COL.C_BANK_AMT))
      
      pData(COL.C_BALANCE_AMT) = Format_Money(cls.GetValue(COL.C_BALANCE_AMT))
      oldBalanceAmt = pData(COL.C_BALANCE_AMT)
      
      pData(COL.C_USABLE_AMT) = Format_Money(cls.GetValue(COL.C_USABLE_AMT))
      oldUsableAmt = pData(COL.C_USABLE_AMT)
      
      pData(COL.C_STATUS_DESC) = cls.GetValue(COL.C_STATUS_DESC)
      pData(COL.C_CREATE_DATETIME) = ThaiDate(cls.GetValue(COL.C_CREATE_DATETIME))
      pData(COL.C_CREATE_USER) = cls.GetValue(COL.C_CREATE_USER)

      'Dont Display in Grid
      pData(COL.C_HIS_ID) = cls.GetValue(COL.C_HIS_ID)
      pData(COL.C_CHEQUE_AMT) = cls.GetValue(COL.C_CHEQUE_AMT)
      pData(COL.C_BOOK_BANK_TYPE) = cls.GetValue(COL.C_BOOK_BANK_TYPE)
      pData(COL.c_status) = cls.GetValue(COL.c_status)

      oldBookBankId = pData(COL.C_BOOK_BANK_ID)
      mCArray.Add pData
   Next i
    
    'Sum Last Record
   pDataSum(COL.C_ORG_FULLCODE) = oldOrgFullCode
   pDataSum(COL.C_ORG_NAME) = oldOrgName
   pDataSum(COL.C_BOOK_BANK_NO) = oldBookBankNo
   pDataSum(COL.C_BOOK_BANK_NAME) = oldBookBankName
   pDataSum(COL.C_BOOK_BANK_TYPE_DESC) = oldBookBankTypeDesc
   pDataSum(COL.C_DESCRIPTION) = "สรุปยอด ณ วันที่ " & oldTransDate
   pDataSum(COL.C_BALANCE_AMT) = oldBalanceAmt
   pDataSum(COL.C_USABLE_AMT) = oldUsableAmt
   mCArray.Add pDataSum
    
    LoadData = True

BEFORE_EXIT:
   mCGridEX.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub cboBankType_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
  
   ClearGrid
   
   If cboBankType.text = BOOK_BANK_TYPE_E_NAME Or cboBankType.text = BOOK_BANK_TYPE_T_NAME Then
        mskAccountCode.text = ""
        mskAccountCode.Enabled = False
   Else
        mskAccountCode.Enabled = True
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboBankType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboStatus_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
  
   ClearGrid
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboStatus_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkToFile_Click()
On Error GoTo ErrHandle

   If chkToFile.value = CHECKED Then
      cmdToFile.Enabled = True

      txtToFile.Locked = False
      txtToFile.text = gAppPathReport & SCREEN_ID & ".csv"
   Else
      cmdToFile.Enabled = False
      txtToFile.text = ""
      txtToFile.Locked = True
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkToFile_Click")
   Err.Raise gErrhandler.LastErrNo, "chkToFile_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdCalen_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClickCalendar(mskDate.Item(Index))
   If Not mLock Is Nothing Then mLock.UnlockUI
   If mskDate.Item(Index).Enabled Then mskDate.Item(Index).SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCalen_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   
   Call ClearField
   Call ClearGrid

   If mskOrg(0).Enabled = True Then mskOrg(0).SetFocus

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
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

Private Sub cmdOrg_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call OnCmdOrgClick(mskOrg(Index), txtOrgName(Index))

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   Dim cls As clsPrintGrid
   Set cls = New clsPrintGrid
   Load frmPreview

   Set cls.VSPrinter = frmPreview.mSVSP
   Set cls.initGrid = mCGridEX
   cls.set_SCREEN_ID = SCREEN_ID
   cls.set_TITLE_NAME = TITLE_NAME
   cls.SET_ORIENTATION = orLandscape
   cls.set_CONDITION = mCondition
   cls.ColumnFormat = "30|60|50|60|50|45|70|50|40|40|40|50|60|55|30|45|45"
   cls.ColumnAdjust = "0|0|0|0|0|0.8|0.9|0|0|0|0|0|0|0.9|0|0|0"

   If chkToFile.value Then
      If Not ValidateFileName(Trim$(txtToFile.text)) Then Unload frmPreview: GoTo BEFORE_EXIT
      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.FileName = Trim$(txtToFile.text)
      Call frmPreview.mSVSP.OpenSaveFile
   Else
      frmPreview.mSVSP.SaveFile = False
   End If

   If Not cls.Previews(mErrCode) Then GoTo BEFORE_EXIT

   Call Openform_Child(frmPreview, frmMain.hWnd, True)
  
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrint_Click")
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
   
   ClearResult
   grdEX.Enabled = False

   If Not Validate Then GoTo BEFORE_EXIT
   
   If Not LoadData Then
      iMode = Initial
      mLock.UnlockUI
      If mskOrg(0).Visible And mskOrg(0).Enabled Then mskOrg(0).SetFocus
   Else
      iMode = Ready
      mLock.UnlockUI
      If grdEX.Visible And grdEX.Enabled Then grdEX.SetFocus
   End If
   
   tmSum = 0
   grdEX.Enabled = True
   Call setModePrint(iMode)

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

Private Sub cmdToFile_Click()
On Error GoTo ErrHandle
   
   If Not SelectFileDialog(cmdDialog, txtToFile) Then
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdToFile_Click")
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
   
   SCREEN_NO = "ACCM102"
   Me.tag = SCREEN_NO
   
   Call InitForm_Style(Me, True, True)
   Call Init_Grid
   Call InitCtrlProperty

   
   iMode = Initial
   Call setModePrint(iMode)
   
   mskOrg(0).text = Format_Org(gUser.ORG_FULLCODE)
   mskOrg(0).tag = gUser.ORG_ID
   txtOrgName(0).text = gUser.Org_Name
'   mskAccountCode.Mask = gConstAccountFormat
     
   If gUser.ORG_CENTER = "Y" Then
      mskOrg(1).text = gConstOrgFormat
      mskOrg(1).tag = ""
      txtOrgName(1).text = ""
      mskOrg(0).Enabled = True
      cmdOrg(0).Enabled = True
   Else
      mskOrg(1).text = Format_Org(gUser.ORG_FULLCODE)
      mskOrg(1).tag = gUser.ORG_ID
      txtOrgName(1).text = gUser.Org_Name
      mskOrg(0).Enabled = False
      cmdOrg(0).Enabled = False
      mskOrg(1).Enabled = False
      cmdOrg(1).Enabled = False
   End If
   
    'ประเภทบัญชี
   Call LoadComboBankType
   
   'สถานะบัญชี
   Call LoadComboStatus

BEFORE_EXIT:
   If Not mLock.UnlockUI Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock.UnlockUI Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub LoadComboBankType()
On Error GoTo ErrHandle

   Dim pData(COL_COMBO.count) As String
   
   Set mCArray_BankType = New CgrdArray
   Call mCArray_BankType.init(COL_COMBO.count)
   mCArray_BankType.Clear
   cboBankType.Clear
   
   mCArray_BankType.Add pData
   cboBankType.AddItem "ทั้งหมด"
   
   pData(COL_COMBO.c_status) = BOOK_BANK_TYPE_S
   pData(COL_COMBO.C_NAME) = BOOK_BANK_TYPE_S_NAME
   mCArray_BankType.Add pData
   Call cboBankType.AddItem(pData(COL_COMBO.C_NAME))
   
   pData(COL_COMBO.c_status) = BOOK_BANK_TYPE_M
   pData(COL_COMBO.C_NAME) = BOOK_BANK_TYPE_M_NAME
   mCArray_BankType.Add pData
   Call cboBankType.AddItem(pData(COL_COMBO.C_NAME))
   
   pData(COL_COMBO.c_status) = BOOK_BANK_TYPE_C
   pData(COL_COMBO.C_NAME) = BOOK_BANK_TYPE_C_NAME
   mCArray_BankType.Add pData
   Call cboBankType.AddItem(pData(COL_COMBO.C_NAME))
   
   If gUser.ORG_CENTER = "Y" Then
      pData(COL_COMBO.c_status) = BOOK_BANK_TYPE_E
      pData(COL_COMBO.C_NAME) = BOOK_BANK_TYPE_E_NAME
      mCArray_BankType.Add pData
      Call cboBankType.AddItem(pData(COL_COMBO.C_NAME))
   End If
   
   pData(COL_COMBO.c_status) = BOOK_BANK_TYPE_T
   pData(COL_COMBO.C_NAME) = BOOK_BANK_TYPE_T_NAME
   mCArray_BankType.Add pData
   Call cboBankType.AddItem(pData(COL_COMBO.C_NAME))
   
   pData(COL_COMBO.c_status) = BOOK_BANK_TYPE_O
   pData(COL_COMBO.C_NAME) = BOOK_BANK_TYPE_O_NAME
   mCArray_BankType.Add pData
   Call cboBankType.AddItem(pData(COL_COMBO.C_NAME))

   pData(COL_COMBO.c_status) = BOOK_BANK_TYPE_K
   pData(COL_COMBO.C_NAME) = BOOK_BANK_TYPE_K_NAME
   mCArray_BankType.Add pData
   Call cboBankType.AddItem(pData(COL_COMBO.C_NAME))

   cboBankType.listindex = 0

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadComboBankType")
   Err.Raise gErrhandler.LastErrNo, "LoadComboBankType", gErrhandler.LastErrMsg
End Sub

Private Sub LoadComboStatus()
On Error GoTo ErrHandle

   Dim pData(COL_COMBO.count) As String
   
   Set mCArray_Status = New CgrdArray
   Call mCArray_Status.init(COL_COMBO.count)
   mCArray_Status.Clear
   cboStatus.Clear
   
   mCArray_Status.Add pData
   cboStatus.AddItem "ทั้งหมด"
   
   pData(COL_COMBO.c_status) = "Y"
   pData(COL_COMBO.C_NAME) = "ใช้งาน"
   mCArray_Status.Add pData
   Call cboStatus.AddItem(pData(COL_COMBO.C_NAME))
   
   pData(COL_COMBO.c_status) = "N"
   pData(COL_COMBO.C_NAME) = "ยกเลิก"
   mCArray_Status.Add pData
   Call cboStatus.AddItem(pData(COL_COMBO.C_NAME))
   
   cboStatus.listindex = 0
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadComboStatus")
   Err.Raise gErrhandler.LastErrNo, "LoadComboStatus", gErrhandler.LastErrMsg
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

Private Sub setModePrint(Mode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case Mode
      Case Initial
         cmdPrint.Visible = True
         cmdPrint.Enabled = False
         chkToFile.value = UNCHECKED
         chkToFile.Enabled = False
         txtToFile.text = ""
         txtToFile.Locked = True
         cmdToFile.Enabled = False
         
      Case Ready
         cmdPrint.Visible = True
         cmdPrint.Enabled = True
         chkToFile.Enabled = True
         
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "setModePrint")
   Err.Raise gErrhandler.LastErrNo, "setModePrint", gErrhandler.LastErrMsg
End Sub

Private Sub InitCtrlProperty()
   On Error GoTo ErrHandle

   Dim iTabIndex As Integer
   
   Call SetCtrlProperty(mskOrg(0), iTabIndex)
   Call SetCtrlProperty(cmdOrg(0), iTabIndex)
   Call SetSmartTextBoxProperty(txtOrgName(0), iTabIndex, True)
   
   Call SetCtrlProperty(mskOrg(1), iTabIndex)
   Call SetCtrlProperty(cmdOrg(1), iTabIndex)
   Call SetSmartTextBoxProperty(txtOrgName(1), iTabIndex, True)
   
   Call SetCtrlProperty(mskDate(0), iTabIndex)
   Call SetCtrlProperty(cmdCalen(0), iTabIndex)
   Call SetCtrlProperty(mskDate(1), iTabIndex)
   Call SetCtrlProperty(cmdCalen(1), iTabIndex)
   
   Call SetCtrlProperty(mskDate(2), iTabIndex)
   Call SetCtrlProperty(cmdCalen(2), iTabIndex)
   Call SetCtrlProperty(mskDate(3), iTabIndex)
   Call SetCtrlProperty(cmdCalen(3), iTabIndex)
   
   Call SetCtrlProperty(cboBankType, iTabIndex)
   Call SetSmartTextBoxProperty(txtAccountName, iTabIndex, , , 100)
   Call SetCtrlProperty(mskAccountCode, iTabIndex)
   Call SetCtrlProperty(cboStatus, iTabIndex)

   Call SetCtrlProperty(cmdSearch, iTabIndex)
   Call SetCtrlProperty(cmdClear, iTabIndex)
   Call SetCtrlProperty(grdEX, iTabIndex)
   Call SetCtrlProperty(cmdPrint, iTabIndex)
   Call SetCtrlProperty(chkToFile, iTabIndex)
   Call SetCtrlProperty(txtToFile, iTabIndex)
   Call SetCtrlProperty(cmdToFile, iTabIndex)
   Call SetCtrlProperty(cmdExit, iTabIndex)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCtrlProperty")
   Err.Raise gErrhandler.LastErrNo, "InitCtrlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub SetPrintCondition()
On Error GoTo ErrHandle
   Dim pCondition As String
   Dim separateChar As String
   Dim strTemp As String

   mCondition = ""
   separateChar = ""
         
'   If Not Trim$(txtYearAccs169.text) = "" Then
'      mCondition = mCondition & separateChar & Label3.Caption & " : " & txtYearAccs169.text
'      separateChar = ", "
'   End If
'
'   If Not mskOrg.text = gConstOrgAddressFormat Then
'      mCondition = mCondition & separateChar & Label1.Caption & " " & mskOrg.text & " : " & txtOrgName.text
'      separateChar = ", "
'   End If
'
'   If Not cboExp.text = "" Then
'      mCondition = mCondition & separateChar & Label2.Caption & " : " & cboExp.text
'      separateChar = ", "
'   End If
'
'   If Not mskDate(0).text = gConstMskDate Then
'      mCondition = mCondition & separateChar & Label7.Caption & " : " & mskDate(0).text
'      If Not mskDate(1).text = "" Then
'         separateChar = " "
'         mCondition = mCondition & separateChar & Label4.Caption & " : " & mskDate(1).text
'      End If
'   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetPrintCondition")
   Err.Raise gErrhandler.LastErrNo, "SetPrintCondition", gErrhandler.LastErrMsg
End Sub

Private Sub mskAccountCode_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   ClearGrid

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskAccountCode_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskAccountCode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskAccountCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearGrid
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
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

Private Sub mskOrg_Change(Index As Integer)
On Error GoTo ErrHandle

   mskOrg(Index).tag = ""
   txtOrgName(Index).text = ""
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_GotFocus(Index As Integer)
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskOrg(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then Exit Sub
   
   Dim cls As clsOrg
   Set cls = New clsOrg
   
   If KeyAscii <> vbKeyReturn Then GoTo BEFORE_EXIT
   If Not GetOrg_Acc(cls, mskOrg(Index)) Then GoTo BEFORE_EXIT
   
   mskOrg(Index).text = cls.ORG_FULLCODE
   mskOrg(Index).tag = cls.ORG_ID
   txtOrgName(Index).text = cls.Org_Name
      
BEFORE_EXIT:
   Set cls = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   If mskOrg(Index).Visible And mskOrg(Index).Enabled Then
      mskOrg(Index).SetFocus
   End If
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAccountName_Change()
On Error GoTo ErrHandle

   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAccountName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAccountName_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtAccountName)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAccountName_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
