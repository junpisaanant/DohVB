VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmACCS162 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7485
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11940
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7485
   ScaleWidth      =   11940
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   30
      TabIndex        =   5
      Top             =   6600
      Width           =   1210
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10505
      TabIndex        =   4
      Top             =   6600
      Width           =   1210
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   8490
      Top             =   6630
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6555
      Left            =   0
      TabIndex        =   6
      Top             =   0
      Width           =   11715
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H8000000C&
         Height          =   3300
         Left            =   90
         TabIndex        =   31
         Top             =   2760
         Width           =   11535
         Begin GridEX20.GridEX grdEX 
            Height          =   3195
            Left            =   0
            TabIndex        =   32
            Top             =   90
            Width           =   11535
            _ExtentX        =   20346
            _ExtentY        =   5636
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
            FormatStyle(1)  =   "frmACCS162.frx":0000
            FormatStyle(2)  =   "frmACCS162.frx":015C
            FormatStyle(3)  =   "frmACCS162.frx":020C
            FormatStyle(4)  =   "frmACCS162.frx":02C0
            FormatStyle(5)  =   "frmACCS162.frx":0398
            FormatStyle(6)  =   "frmACCS162.frx":0450
            ImageCount      =   0
            PrinterProperties=   "frmACCS162.frx":0530
         End
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   2625
         Left            =   90
         TabIndex        =   8
         Top             =   150
         Width           =   11535
         Begin EMS.SmartTextBox txtYearAccs162 
            Height          =   315
            Left            =   2040
            TabIndex        =   38
            Top             =   270
            Width           =   735
            _ExtentX        =   1296
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
            InputStyle      =   1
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
         Begin VB.Frame Frame2 
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   0  'None
            Height          =   495
            Left            =   2070
            TabIndex        =   33
            Top             =   2070
            Width           =   5175
            Begin VB.OptionButton SOption1 
               BackColor       =   &H00FFFFFF&
               Caption         =   "ส่งให้สำนัก ฯ"
               Height          =   315
               Left            =   120
               TabIndex        =   36
               Top             =   120
               Width           =   1365
            End
            Begin VB.OptionButton SOption2 
               BackColor       =   &H00FFFFFF&
               Caption         =   "รับเงินโอน"
               Height          =   315
               Left            =   1680
               TabIndex        =   35
               Top             =   120
               Width           =   1335
            End
            Begin VB.OptionButton SOption3 
               BackColor       =   &H00FFFFFF&
               Caption         =   "ทั้งหมด"
               Height          =   315
               Left            =   3600
               TabIndex        =   34
               Top             =   120
               Value           =   -1  'True
               Width           =   855
            End
         End
         Begin VB.CommandButton cmdCalen 
            Enabled         =   0   'False
            Height          =   315
            Index           =   1
            Left            =   5535
            Picture         =   "frmACCS162.frx":0708
            Style           =   1  'Graphical
            TabIndex        =   22
            TabStop         =   0   'False
            Top             =   645
            Width           =   375
         End
         Begin VB.CommandButton cmdFindOrgName1 
            Caption         =   "..."
            Height          =   315
            Left            =   2790
            TabIndex        =   19
            TabStop         =   0   'False
            Top             =   1005
            Width           =   375
         End
         Begin VB.CommandButton cmdCalen 
            Height          =   315
            Index           =   0
            Left            =   3240
            Picture         =   "frmACCS162.frx":0E08
            Style           =   1  'Graphical
            TabIndex        =   18
            TabStop         =   0   'False
            Top             =   630
            Width           =   375
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   9960
            TabIndex        =   17
            Top             =   270
            Width           =   1210
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   9960
            TabIndex        =   16
            Top             =   680
            Width           =   1210
         End
         Begin VB.CommandButton cmdFindOrgName2 
            Caption         =   "..."
            Height          =   315
            Left            =   2790
            TabIndex        =   10
            TabStop         =   0   'False
            Top             =   1380
            Width           =   375
         End
         Begin MSMask.MaskEdBox MskOrg2Accs162 
            Height          =   315
            Left            =   2040
            TabIndex        =   9
            Top             =   1365
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtOrg2Accs162 
            Height          =   315
            Left            =   3210
            TabIndex        =   11
            TabStop         =   0   'False
            Top             =   1365
            Width           =   4605
            _ExtentX        =   8123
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
         Begin EMS.SmartTextBox txtOrgAccs162 
            Height          =   315
            Left            =   3210
            TabIndex        =   20
            TabStop         =   0   'False
            Top             =   1005
            Width           =   4605
            _ExtentX        =   8123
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
         Begin MSMask.MaskEdBox MskOrgAccs162 
            Height          =   315
            Left            =   2040
            TabIndex        =   21
            Top             =   1020
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox Mskdate 
            Height          =   315
            Index           =   0
            Left            =   2040
            TabIndex        =   23
            Top             =   645
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox Mskdate 
            Height          =   315
            Index           =   1
            Left            =   4380
            TabIndex        =   24
            Top             =   630
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin VB.Frame Frame6 
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   0  'None
            Height          =   495
            Left            =   2070
            TabIndex        =   12
            Top             =   1740
            Width           =   6615
            Begin VB.OptionButton TOption4 
               BackColor       =   &H00FFFFFF&
               Caption         =   "ข้ามปีงบประมาณ"
               Height          =   315
               Left            =   3600
               TabIndex        =   40
               Top             =   120
               Width           =   1575
            End
            Begin VB.OptionButton TOption3 
               BackColor       =   &H00FFFFFF&
               Caption         =   "ทั้งหมด"
               Height          =   315
               Left            =   5520
               TabIndex        =   15
               Top             =   120
               Value           =   -1  'True
               Width           =   855
            End
            Begin VB.OptionButton TOption2 
               BackColor       =   &H00FFFFFF&
               Caption         =   "สิ้นปีงบประมาณ"
               Height          =   315
               Left            =   1680
               TabIndex        =   14
               Top             =   120
               Width           =   1425
            End
            Begin VB.OptionButton TOption1 
               BackColor       =   &H00FFFFFF&
               Caption         =   "ระหว่างปี"
               Height          =   315
               Left            =   120
               TabIndex        =   13
               Top             =   120
               Width           =   975
            End
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ประเภท"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1425
            TabIndex        =   37
            Top             =   1890
            Width           =   555
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ขั้นตอน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1455
            TabIndex        =   30
            Top             =   2220
            Width           =   525
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ปีงบประมาณ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1050
            TabIndex        =   29
            Top             =   330
            Width           =   870
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึงวันที่ "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3780
            TabIndex        =   28
            Top             =   705
            Width           =   540
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่โอนเงิน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1050
            TabIndex        =   27
            Top             =   705
            Width           =   870
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1740
            TabIndex        =   26
            Top             =   1425
            Width           =   180
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ศูนย์เครื่องจักรกลผู้โอน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   270
            TabIndex        =   25
            Top             =   1080
            Width           =   1650
         End
      End
      Begin EMS.SmartTextBox txtSumAccs162 
         Height          =   315
         Left            =   9660
         TabIndex        =   39
         TabStop         =   0   'False
         Top             =   6120
         Width           =   1830
         _ExtentX        =   3228
         _ExtentY        =   556
         Alignment       =   1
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
      Begin VB.Label Label8 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "จำนวนเงินรวม "
         ForeColor       =   &H00000000&
         Height          =   330
         Left            =   8280
         TabIndex        =   7
         Top             =   6150
         Width           =   1200
      End
   End
   Begin VB.Frame fraToFile 
      BackColor       =   &H00FFFFFF&
      Height          =   525
      Left            =   1350
      TabIndex        =   0
      Top             =   6510
      Width           =   7100
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Height          =   315
         Left            =   6570
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   150
         Width           =   375
      End
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File"
         Height          =   255
         Left            =   90
         TabIndex        =   1
         Top             =   180
         Width           =   1005
      End
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1170
         TabIndex        =   3
         Top             =   150
         Width           =   5370
         _ExtentX        =   9472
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
End
Attribute VB_Name = "frmACCS162"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI

Private Const MODULE_NAME = "frmACCS162"
Private Const SCREEN_ID = "ACCS162"
Private Const TITLE_NAME = "สืบค้นข้อมูลการโอนเงินกลับสำนักเครื่องกลและสื่อสาร"
Private CountAct As Long
Private Const FilterPic = "Text (*.txt)|*.txt"
Private mErrCode As Long

Private SCREEN_NO As String
Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private mCondition As String
Dim blnEOF As Boolean

Dim tmSum As Double
Private iMode As Enum_ScrMode

Private Enum COL
   C_SEQ = 0
   C_ORG_DESCRIPTION
   C_END_OF_YEAR_FLAG
   BUDGET_YEAR
   TRANSFER_DATE
   TOTAL_AMT
   stage
   RECEIVE_DATE
   TRANSFER_REF_NO
   ORG_ID
   ORG_FULLCODE
   Org_Name
   count
End Enum

Private Sub Init_Grid()
On Error GoTo ErrHandle

Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdEX, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกลผู้โอน", 10, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภท", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบประมาณ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่โอนเงิน", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 6, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นตอน", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่รับเงินโอน", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่อ้างอิง", 6, jgexAlignLeft)

   m_TotalWidth = 42
   
   Call CrateGrid(grdEX, m_GXColumns, m_TotalWidth, 300)
   Call mCArray.init(COL.count)
   Call mCGridEX.InitObject(grdEX, mCArray, , False)

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle

Dim obj As control

   txtYearAccs162.text = ""
   txtToFile.text = ""
   txtSumAccs162.text = ""
   
   Mskdate(0).text = gConstMskDate
   Mskdate(1).text = gConstMskDate
   
   If gUser.ORG_CENTER = "Y" Then
      MskOrgAccs162.text = gConstOrgFormat
      MskOrgAccs162.tag = ""
      txtOrgAccs162.text = ""
      
      MskOrg2Accs162.text = gConstOrgFormat
      MskOrg2Accs162.tag = ""
      txtOrg2Accs162.text = ""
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

   If Len(Trim$(txtYearAccs162.text)) <> 0 Then
      If Len(Trim$(txtYearAccs162.text)) <> 4 Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ 4 หลัก ", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtYearAccs162.SetFocus
      GoTo BEFORE_EXIT
      End If
   End If

   If Not AccValidate_Date_FromTo(Mskdate(0).text, Mskdate(1).text, " วันที่โอนขายเงิน", " วันที่ถึง ") Then
      mLock.UnlockUI
      Mskdate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Mskdate(1).text = gConstMskDate Then Mskdate(1).text = Mskdate(0).text
   
   If Not Global_Validate_OrgCode_FromTo(MskOrgAccs162, MskOrg2Accs162, txtOrgAccs162, txtOrg2Accs162, False, True, "ศูนย์เครื่องจักรกลผู้โอน จาก", "ศูนย์เครื่องจักรกล ถึง") Then
      mLock.UnlockUI
      GoTo BEFORE_EXIT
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
   Dim pData(COL.count) As String
   Dim i As Long
   Dim cls As clsPipeData
   
   Dim sBUDGET_YEAR As String
   Dim sDATE_FROM As String
   Dim sDATE_TO As String
   Dim sOption As String
   Dim sTOption As String
   
   Dim sOrgFrom As String
   Dim sOrgTo As String
   Dim bFirstDetail As Boolean
   Dim sOldType As String
   Dim sStage As String
   Dim sTotal As String
   
   LoadData = False
   mCArray.Clear
   
   Call SetPrintCondition
   
   sBUDGET_YEAR = Trim$(txtYearAccs162.text)
   sDATE_FROM = Trim$(Mskdate(0).text)
   sDATE_TO = Trim$(Mskdate(1).text)
   sOrgFrom = Trim$(MskOrgAccs162.tag)
   sOrgTo = Trim$(MskOrg2Accs162.tag)
   
   If TOption1.value Then sTOption = "N"
   If TOption2.value Then sTOption = "Y"
   If TOption3.value Then sTOption = ""
   If TOption4.value Then sTOption = "C"
   
   If SOption1.value Then sOption = "S"
   If SOption2.value Then sOption = "R"
   If SOption3.value Then sOption = ""
          
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_FR", Unformat_Org(MskOrgAccs162.text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_TO", Unformat_Org(MskOrg2Accs162.text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TRANSFER_DATE_FR", DateDMY2YMD(sDATE_FROM)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TRANSFER_DATE_TO", DateDMY2YMD(sDATE_TO)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "END_OF_YEAR_FLAG", sTOption) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STAGE", sOption) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, "A1_SrhReturnBudget", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   
   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   Rowcount = val(SASDGetValue(gSaSc, rcode, row_count))
   Set cls = New clsPipeData
   Call cls.init(gSaSc, columnpipe, Rowcount, COL.count, rcode)
   Call cls.SetValue(COL.ORG_ID, "Org_ID")
   Call cls.SetValue(COL.ORG_FULLCODE, "ORG_FULLCODE")
   Call cls.SetValue(COL.Org_Name, "ORG_NAME")
   Call cls.SetValue(COL.BUDGET_YEAR, "BUDGET_YEAR")
   Call cls.SetValue(COL.TRANSFER_DATE, "TRANSFER_DATE ")
   Call cls.SetValue(COL.TOTAL_AMT, "TOTAL_AMT")
   Call cls.SetValue(COL.C_END_OF_YEAR_FLAG, "END_OF_YEAR_FLAG")
   Call cls.SetValue(COL.stage, "STAGE")
   Call cls.SetValue(COL.RECEIVE_DATE, "RECEIVE_DATE")
   Call cls.SetValue(COL.TRANSFER_REF_NO, "TRANSFER_REF_NO")

   For i = 0 To Rowcount - 1
      pData(COL.C_SEQ) = i + 1

      pData(COL.ORG_ID) = cls.GetValue(COL.ORG_ID)
      pData(COL.ORG_FULLCODE) = cls.GetValue(COL.ORG_FULLCODE)
      pData(COL.Org_Name) = cls.GetValue(COL.Org_Name)
      pData(COL.BUDGET_YEAR) = cls.GetValue(COL.BUDGET_YEAR)
      pData(COL.TRANSFER_DATE) = ThaiDate(cls.GetValue(COL.TRANSFER_DATE))
      pData(COL.RECEIVE_DATE) = ThaiDate(cls.GetValue(COL.RECEIVE_DATE))
      pData(COL.TRANSFER_REF_NO) = cls.GetValue(COL.TRANSFER_REF_NO)
      pData(COL.C_ORG_DESCRIPTION) = Format_Org(pData(COL.ORG_FULLCODE)) & " " & pData(COL.Org_Name)

     sTotal = cls.GetValue(COL.TOTAL_AMT)
     tmSum = tmSum + CDbl(sTotal)
     pData(COL.TOTAL_AMT) = Format_Money(str(sTotal))


          sStage = cls.GetValue(COL.stage)
          
         If sStage = "D" Then pData(COL.stage) = "ร่าง"
         If sStage = "S" Then pData(COL.stage) = "ส่งให้สำนักฯ"
         If sStage = "R" Then pData(COL.stage) = "รับเงินโอน"
         If sStage = "A" Then pData(COL.stage) = "ทั้งหมด"
         
         sStage = cls.GetValue(COL.C_END_OF_YEAR_FLAG)
          
         If sStage = "N" Then pData(COL.C_END_OF_YEAR_FLAG) = "ระหว่างปี"
         If sStage = "Y" Then pData(COL.C_END_OF_YEAR_FLAG) = "ประจำปี"
         If sStage = "C" Then pData(COL.C_END_OF_YEAR_FLAG) = "ข้ามปีงบประมาณ"


     mCArray.Add pData
   Next i
   
   'เพิ่มบรรทัดผลรวมเข้าไปใน Grid ด้วย
   pData(COL.C_SEQ) = ""
   pData(COL.ORG_ID) = ""
   pData(COL.ORG_FULLCODE) = ""
   pData(COL.Org_Name) = ""
   pData(COL.C_END_OF_YEAR_FLAG) = ""
   pData(COL.BUDGET_YEAR) = ""
   pData(COL.TRANSFER_DATE) = ""
   pData(COL.stage) = ""
   pData(COL.RECEIVE_DATE) = ""
   pData(COL.TRANSFER_REF_NO) = ""
   pData(COL.C_ORG_DESCRIPTION) = "รวม"
   pData(COL.TOTAL_AMT) = Format_Money(str(tmSum))
   mCArray.Add pData
   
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
   
   Call ClickCalendar(Mskdate.Item(Index))
   If Not mLock Is Nothing Then mLock.UnlockUI
   If Mskdate.Item(Index).Enabled Then Mskdate.Item(Index).SetFocus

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
   txtYearAccs162.SetFocus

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

Private Sub cmdFindOrgName1_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call OnCmdOrgClick(MskOrgAccs162, txtOrgAccs162)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFindOrgName1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFindOrgName2_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call OnCmdOrgClick(MskOrg2Accs162, txtOrg2Accs162)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFindOrgName2_Click")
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
Dim cls As clsPrintGrid

   Set cls = New clsPrintGrid
   Load frmPreview
  
   Set cls.VSPrinter = frmPreview.mSVSP
   Set cls.initGrid = mCGridEX
   cls.set_SCREEN_ID = SCREEN_ID
   cls.set_TITLE_NAME = TITLE_NAME
   cls.SET_ORIENTATION = orLandscape
   cls.set_CONDITION = mCondition
   cls.ColumnFormat = "2|10|3|3|4|6|4|4|6"
   cls.ColumnAdjust = "0|0.9|0.9|0|0|0.9|0|0|0.9"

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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   tmSum = 0
   
   If Not Validate Then GoTo BEFORE_EXIT
   
   If Not LoadData Then
      iMode = Initial
      mLock.UnlockUI
      If txtYearAccs162.Visible And txtYearAccs162.Enabled Then txtYearAccs162.SetFocus
   Else
      txtSumAccs162.text = Format_Money(str(tmSum))
      
      iMode = Ready
      mLock.UnlockUI
      If grdEX.Visible And grdEX.Enabled Then grdEX.SetFocus
   End If
   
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
   Call SetTabIndex
   cmdCalen(0).Picture = LoadResPicture("CALENDAR", 0)
   cmdCalen(1).Picture = LoadResPicture("CALENDAR", 0)
   
   iMode = Initial
   Call setModePrint(iMode)
   
   MskOrgAccs162.text = Format_Org(gUser.ORG_FULLCODE)
   MskOrgAccs162.tag = gUser.ORG_ID
   txtOrgAccs162.text = gUser.Org_Name

   MskOrg2Accs162.text = Format_Org(gUser.ORG_FULLCODE)
   MskOrg2Accs162.tag = gUser.ORG_ID
   txtOrg2Accs162.text = gUser.Org_Name
   
   If gUser.ORG_CENTER = "Y" Then
      MskOrgAccs162.Enabled = True
      cmdFindOrgName1.Enabled = True
   Else
      MskOrgAccs162.Enabled = False
      cmdFindOrgName1.Enabled = False
   End If
   
    If gUser.ORG_CENTER = "Y" Then
      MskOrg2Accs162.Enabled = True
      cmdFindOrgName2.Enabled = True
   Else
      MskOrg2Accs162.Enabled = False
      cmdFindOrgName2.Enabled = False
   End If
   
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


Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
txtSumAccs162.text = ""

   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   Call setModePrint(Initial)
   
   mCondition = ""
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Mskdate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_GotFocus(Index As Integer)
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(Mskdate(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Mskdate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrg2Accs162_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   txtSumAccs162.text = ""
   txtOrg2Accs162.text = ""
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   Call setModePrint(Initial)
   
   mCondition = ""
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskOrg2Accs162_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrg2Accs162_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(MskOrg2Accs162)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskOrg2Accs162_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrgAccs162_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   txtSumAccs162.text = ""
   txtOrgAccs162.text = ""
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   Call setModePrint(Initial)
   
   mCondition = ""
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskOrgAccs162_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrgAccs162_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(MskOrgAccs162)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskOrgAccs162_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrgAccs162_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim cls As clsOrg

   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   If Not GetOrg_Acc(cls, MskOrgAccs162) Then
      GoTo BEFORE_EXIT
   End If
   txtOrgAccs162.text = cls.Org_Name
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskOrgAccs162_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrg2Accs162_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim cls As clsOrg

   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   If Not GetOrg_Acc(cls, MskOrg2Accs162) Then
      GoTo BEFORE_EXIT
   End If
   
   txtOrg2Accs162.text = cls.Org_Name
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskOrg2Accs162_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle

   Dim Index As Integer
   
   Index = 0
   txtYearAccs162.TabIndex = Index
   Index = Index + 1
   Mskdate(0).TabIndex = Index
   Index = Index + 1
   cmdCalen(0).TabIndex = Index
   Index = Index + 1
   Mskdate(1).TabIndex = Index
   Index = Index + 1
   cmdCalen(1).TabIndex = Index
   Index = Index + 1
   MskOrgAccs162.TabIndex = Index
   Index = Index + 1
   cmdFindOrgName1.TabIndex = Index
   Index = Index + 1
   MskOrg2Accs162.TabIndex = Index
   Index = Index + 1
   cmdFindOrgName2.TabIndex = Index
   Index = Index + 1
   TOption1.TabIndex = Index
   Index = Index + 1
   TOption2.TabIndex = Index
   Index = Index + 1
   TOption4.TabIndex = Index
   Index = Index + 1
   TOption3.TabIndex = Index
   Index = Index + 1
   SOption1.TabIndex = Index
   Index = Index + 1
   SOption2.TabIndex = Index
   Index = Index + 1
   SOption3.TabIndex = Index
   Index = Index + 1

   cmdSearch.TabIndex = Index
   Index = Index + 1
   cmdClear.TabIndex = Index
   Index = Index + 1
   grdEX.TabIndex = Index
   Index = Index + 1
   cmdPrint.TabIndex = Index
   Index = Index + 1
   chkToFile.TabIndex = Index
   Index = Index + 1
   txtToFile.TabIndex = Index
   Index = Index + 1
   cmdToFile.TabIndex = Index
   Index = Index + 1
   cmdExit.TabIndex = Index

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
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

Private Sub SOption1_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   txtSumAccs162.text = ""
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   Call setModePrint(Initial)
   
   mCondition = ""
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "SOption1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SOption2_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   txtSumAccs162.text = ""
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   Call setModePrint(Initial)
   
   mCondition = ""
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "SOption2_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SOption3_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   txtSumAccs162.text = ""
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   Call setModePrint(Initial)
   
   mCondition = ""
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "SOption3_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub TOption1_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   txtSumAccs162.text = ""
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   Call setModePrint(Initial)
      
   mCondition = ""
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "TOption1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub TOption2_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   txtSumAccs162.text = ""
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   Call setModePrint(Initial)
   
   mCondition = ""
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "TOption2_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub TOption3_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   txtSumAccs162.text = ""
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   Call setModePrint(Initial)
   
   mCondition = ""
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "TOption3_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub TOption4_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   txtSumAccs162.text = ""
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   Call setModePrint(Initial)
      
   mCondition = ""
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "TOption4_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYearAccs162_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   txtSumAccs162.text = ""
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   Call setModePrint(Initial)
   
   mCondition = ""
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtYearAccs162_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYearAccs162_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtYearAccs162)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYearAccs162_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetPrintCondition()
On Error GoTo ErrHandle
   Dim pCondition As String
   Dim separateChar As String
   Dim strTemp As String

   mCondition = ""
   separateChar = ""
         
   If Not Trim$(txtYearAccs162.text) = "" Then
      mCondition = mCondition & separateChar & Label5.Caption & " : " & txtYearAccs162.text
      separateChar = ", "
   End If
   
   If Not Mskdate(0).text = gConstMskDate Then
      mCondition = mCondition & separateChar & Label7.Caption & " : " & Mskdate(0).text
      If Not Mskdate(1).text = "" Then
         separateChar = " "
         mCondition = mCondition & separateChar & Label4.Caption & " : " & Mskdate(1).text
      End If
      separateChar = ", "
   End If
   
   If Not MskOrgAccs162.text = gConstOrgAddressFormat Then
      mCondition = mCondition & separateChar & Label1.Caption & " " & MskOrgAccs162.text & " : " & txtOrgAccs162.text
      If Not MskOrg2Accs162.text = gConstOrgAddressFormat Then
         mCondition = mCondition & separateChar & " " & Label2.Caption & " " & MskOrg2Accs162.text & " : " & txtOrg2Accs162.text
      End If
      separateChar = ", "
   End If
   
   strTemp = ""
   If TOption1.value Then
      strTemp = TOption1.Caption
   ElseIf TOption2.value Then
      strTemp = TOption2.Caption
   ElseIf TOption3.value Then
      strTemp = TOption3.Caption
   End If
   mCondition = mCondition & separateChar & Label3.Caption & " : " & strTemp
   separateChar = ", "
   
   strTemp = ""
   If SOption1.value Then
      strTemp = SOption1.Caption
   ElseIf SOption2.value Then
      strTemp = SOption2.Caption
   ElseIf SOption3.value Then
      strTemp = SOption3.Caption
   End If
   mCondition = mCondition & separateChar & Label6.Caption & " : " & strTemp
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetPrintCondition")
   Err.Raise gErrhandler.LastErrNo, "SetPrintCondition", gErrhandler.LastErrMsg
End Sub
