VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form frmACCS238 
   BackColor       =   &H80000014&
   BorderStyle     =   0  'None
   Caption         =   "ข้อมูลรหัสยี่ห้อเครื่องจักรกล"
   ClientHeight    =   7620
   ClientLeft      =   225
   ClientTop       =   1995
   ClientWidth     =   12225
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7620
   ScaleWidth      =   12225
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdExport 
      Caption         =   "นำลงไฟล์"
      Height          =   375
      Left            =   90
      TabIndex        =   23
      Top             =   6600
      Width           =   1335
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   585
      Left            =   1560
      TabIndex        =   3
      Top             =   6480
      Width           =   6645
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Height          =   345
         Left            =   6150
         TabIndex        =   5
         Top             =   150
         Width           =   375
      End
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File :"
         Height          =   285
         Left            =   120
         TabIndex        =   4
         Top             =   210
         Width           =   1095
      End
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1230
         TabIndex        =   6
         Top             =   180
         Width           =   4845
         _ExtentX        =   8546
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
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10335
      TabIndex        =   2
      Top             =   6600
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6495
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11715
      Begin VB.Frame Frame 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการสืบค้น"
         Height          =   1815
         Index           =   0
         Left            =   90
         TabIndex        =   1
         Top             =   120
         Width           =   11535
         Begin EMS.SmartTextBox txtRentYear 
            Height          =   315
            Left            =   7695
            TabIndex        =   31
            Top             =   1350
            Width           =   795
            _ExtentX        =   1402
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin VB.ComboBox cboMonth 
            Height          =   315
            Left            =   5700
            Style           =   2  'Dropdown List
            TabIndex        =   29
            Top             =   1350
            Width           =   1605
         End
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Left            =   3030
            TabIndex        =   27
            TabStop         =   0   'False
            Top             =   300
            Width           =   3825
            _ExtentX        =   6747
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
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Enabled         =   0   'False
            Height          =   320
            Left            =   2610
            TabIndex        =   25
            Top             =   300
            Width           =   375
         End
         Begin VB.ComboBox cboStatus 
            Height          =   315
            Left            =   1860
            Style           =   2  'Dropdown List
            TabIndex        =   22
            Top             =   1350
            Width           =   2265
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   0
            Left            =   2970
            Style           =   1  'Graphical
            TabIndex        =   16
            TabStop         =   0   'False
            Top             =   660
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   1
            Left            =   6150
            Style           =   1  'Graphical
            TabIndex        =   15
            TabStop         =   0   'False
            Top             =   660
            Width           =   375
         End
         Begin VB.ComboBox cboRenterType 
            Height          =   315
            Left            =   1860
            Style           =   2  'Dropdown List
            TabIndex        =   13
            Top             =   990
            Width           =   2085
         End
         Begin VB.CommandButton cmdRenter 
            Caption         =   "..."
            Height          =   320
            Left            =   4650
            TabIndex        =   9
            Top             =   990
            Width           =   375
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   9900
            TabIndex        =   8
            Top             =   240
            Width           =   1335
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   9900
            TabIndex        =   7
            Top             =   720
            Width           =   1335
         End
         Begin EMS.SmartTextBox txtRenterName 
            Height          =   315
            Left            =   5025
            TabIndex        =   10
            TabStop         =   0   'False
            Top             =   990
            Width           =   3465
            _ExtentX        =   6112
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
         Begin EMS.SmartTextBox txtRenterCode 
            Height          =   315
            Left            =   3945
            TabIndex        =   11
            Top             =   990
            Width           =   705
            _ExtentX        =   1244
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   5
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
            Left            =   1860
            TabIndex        =   17
            Top             =   660
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            AllowPrompt     =   -1  'True
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   1
            Left            =   5055
            TabIndex        =   18
            Top             =   660
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            AllowPrompt     =   -1  'True
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskOrg 
            Height          =   315
            Left            =   1860
            TabIndex        =   26
            Top             =   300
            Width           =   705
            _ExtentX        =   1244
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ปี"
            Height          =   195
            Left            =   7410
            TabIndex        =   30
            Top             =   1410
            Width           =   225
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ค่าเช่าประจำเดือน"
            Height          =   195
            Left            =   4230
            TabIndex        =   28
            Top             =   1410
            Width           =   1365
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ศูนย์ฯ ผู้ให้เช่า"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   705
            TabIndex        =   24
            Top             =   330
            Width           =   1095
         End
         Begin VB.Label lblStatus 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "สถานะค่าเช่า"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   900
            TabIndex        =   21
            Top             =   1410
            Width           =   900
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่ส่งค่าเช่าให้งานบัญชี"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   0
            Left            =   75
            TabIndex        =   20
            Top             =   713
            Width           =   1725
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึงวันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   1
            Left            =   4485
            TabIndex        =   19
            Top             =   713
            Width           =   495
         End
         Begin VB.Label lblRenter 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ผู้เช่า"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1440
            TabIndex        =   12
            Top             =   1050
            Width           =   360
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   4455
         Left            =   90
         TabIndex        =   14
         Top             =   1950
         Width           =   11520
         _ExtentX        =   20320
         _ExtentY        =   7858
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         PreviewRowLines =   3
         TabKeyBehavior  =   1
         HeaderStyle     =   2
         MethodHoldFields=   -1  'True
         SelectionStyle  =   1
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         ItemCount       =   1
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmACCS238.frx":0000
         FormatStyle(2)  =   "frmACCS238.frx":00E0
         FormatStyle(3)  =   "frmACCS238.frx":023C
         FormatStyle(4)  =   "frmACCS238.frx":02EC
         FormatStyle(5)  =   "frmACCS238.frx":03A0
         FormatStyle(6)  =   "frmACCS238.frx":0478
         FormatStyle(7)  =   "frmACCS238.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS238.frx":0550
      End
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   8310
      Top             =   6600
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
End
Attribute VB_Name = "frmACCS238"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME As String = "frmACCS238"
Private Const SCREEN_ID As String = "ACCS238"
Private Const TITLE_NAME As String = " สืบค้นข้อมูลการใช้งานเครื่องจักรและสรุปรายละเอียดค่าเช่า"

Private Const RENT_STATUS_A_NAME As String = "ออกใบแจ้งหนี้แล้ว"
Private Const RENT_STATUS_S_NAME As String = "ยังไม่ออกใบแจ้งหนี้"

Private Const RENT_STATUS_A_CODE As String = "A"
Private Const RENT_STATUS_S_CODE As String = "S"

Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private mLock As ClsLockUI
Private mErrCode As Long
Dim clsPrt As clsPrintGrid

Private ColumnName() As String

Private Enum COL
   C_NO
   C_SEND_DATE
   C_RENT_ORG_NAME
   C_RENTER_CODE
   C_RENTER_FULL_NAME
   C_RENT_DOC_DESC
   C_DOH_NO
   C_RENT_MM_YYYY
   C_RENT_FROM_DATE
   C_RENT_TO_DATE
   C_WORK_W
   C_WORK_C
   C_WORK_V
   C_WORK_O
   C_WORK_S
   C_RENT_W_AMT
   C_RENT_C_AMT
   C_RENT_V_AMT
   C_RENT_O_AMT
   C_RENT_S_AMT
   C_TOTAL_RENT
   C_DRIVE_AMT
   C_FINE_AMT
   C_CAL_RENT_STATUS
   C_COUNT
End Enum

'================================= Sub Program =================================

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub ClearCondition()
On Error GoTo ErrHandle

   cboRenterType.listindex = 0
   txtRenterCode.Text = ""
   txtRenterCode.tag = ""
   txtRenterName.Text = ""
   mskDate(0).Text = gConstMskDate
   mskDate(1).Text = gConstMskDate
   cboStatus.listindex = 2
   cboMonth.listindex = 0
   txtRentYear.Text = ""
   
   mskOrg.Text = Format_Org(gUser.org_fullcode)
   mskOrg.tag = gUser.org_id
   txtOrgName.Text = gUser.org_name
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearCondition")
   err.Raise gErrhandler.LastErrNo, "ClearCondition", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle

   If grdData.RowCount > 0 Then
      mCArray.Clear
      mCGridEx.Rebind
   End If
   
   chkToFile.value = vbUnchecked
   chkToFile.Enabled = False
   grdData.TabStop = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SetProperty()
On Error GoTo ErrHandle

   cboRenterType.Enabled = True
   cboRenterType.TabStop = True
   
   txtRenterCode.Enabled = True
   txtRenterCode.TabStop = True
   txtRenterCode.alignment = vbCenter
   txtRenterCode.InputStyle = eNormal
   txtRenterCode.MaxLength = 5
   txtRenterCode.MaxValue = 0
   
   cmdRenter.Enabled = True
   cmdRenter.TabStop = True
   
   txtRenterName.Enabled = False
   txtRenterName.TabStop = False
   txtRenterName.alignment = vbLeftJustify
   
   mskDate(0).Enabled = True
   mskDate(0).TabStop = True
   cmdDate(0).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(0).Enabled = True
   cmdDate(0).TabStop = True
   
   mskDate(1).Enabled = True
   mskDate(1).TabStop = True
   cmdDate(1).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(1).Enabled = True
   cmdDate(1).TabStop = True
   
   cboStatus.Enabled = True
   cboStatus.TabStop = True
   
   grdData.TabStop = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetProperty")
   err.Raise gErrhandler.LastErrNo, "SetProperty", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle

   Dim Index As Integer
   
   Index = 0
   mskOrg.TabIndex = Index
   Index = Index + 1
   cmdOrg.TabIndex = Index
   Index = Index + 1
   mskDate(0).TabIndex = Index
   Index = Index + 1
   cmdDate(0).TabIndex = Index
   Index = Index + 1
   mskDate(1).TabIndex = Index
   Index = Index + 1
   cmdDate(1).TabIndex = Index
   Index = Index + 1
   cboRenterType.TabIndex = Index
   Index = Index + 1
   txtRenterCode.TabIndex = Index
   Index = Index + 1
   cmdRenter.TabIndex = Index
   Index = Index + 1
   txtRenterName.TabIndex = Index
   Index = Index + 1
   cboStatus.TabIndex = Index
   Index = Index + 1
   cboMonth.TabIndex = Index
   Index = Index + 1
   txtRentYear.TabIndex = Index
   Index = Index + 1
   cmdSearch.TabIndex = Index
   Index = Index + 1
   cmdClear.TabIndex = Index
   Index = Index + 1
   grdData.TabIndex = Index
   Index = Index + 1
   cmdExport.TabIndex = Index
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
   err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub InitData()
On Error GoTo ErrHandle

   Call InitForm_Style(Me, True, True, True)

   cboRenterType.Clear
   cboRenterType.AddItem RENTER_TYPE_DESC_A
   cboRenterType.AddItem RENTER_TYPE_DESC_B
   cboRenterType.AddItem RENTER_TYPE_DESC_C
   cboRenterType.AddItem RENTER_TYPE_DESC_D
   cboRenterType.listindex = 0
   
   cboStatus.Clear
   cboStatus.AddItem RENT_STATUS_A_NAME
   cboStatus.AddItem RENT_STATUS_S_NAME
   cboStatus.AddItem "ทั้งหมด"
   cboStatus.listindex = 2
   
   chkToFile.value = vbUnchecked
   chkToFile.Enabled = False
   txtToFile.Locked = True
   cmdToFile.Enabled = False
   cmdExport.Enabled = False
   
   cboMonth.Clear
   Call LoadComboMonth(cboMonth)
   Call cboMonth.AddItem("", 0)
   
   mskOrg.Text = Format_Org(gUser.org_fullcode)
   mskOrg.tag = gUser.org_id
   txtOrgName.Text = gUser.org_name
   
   SendKeys "{TAB}"
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitData")
   err.Raise gErrhandler.LastErrNo, "InitData", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Dim fmtCon As JSFmtCondition

Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray
Set clsPrt = New clsPrintGrid

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ส่งค่าเช่าให้งานบัญชี", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์ฯ ผู้ให้เช่า", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสผู้เช่า", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อผู้เช่า", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายละเอียดสัญญาเช่า", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่าประจำเดือน / ปี", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่าจากวันที่", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่าถึงวันที่", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชั่วโมงการทำงานรหัส W", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชั่วโมงการทำงานรหัส C", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชั่วโมงการทำงานรหัส V", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชั่วโมงการทำงานรหัส O", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชั่วโมงการทำงานรหัส S", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่างานตามหน้าที่ปกติ W", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่าฉุกเฉิน / สาธารณะ C", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่างานอื่นๆ ของกรม V", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่างานนอกกรม O", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่ารองาน S", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รวมค่าเช่า", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าพนักงานขับ / ควบคุม", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าปรับ", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะค่าเช่า", 3, jgexAlignLeft)

   m_TotalWidth = 30
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)

   clsPrt.ColumnFormat = "3|5|5|8|8|8|9|5|5|5|5|5|5|5|5|5|5|6|6|5|5|6|4|5"

   Call mCArray.Init(COL.C_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   
   ReDim ColumnName(COL.C_COUNT) As String
      
   ColumnName(COL.C_NO) = "ลำดับที่"
   ColumnName(COL.C_SEND_DATE) = "วันที่ส่งฝ่ายการเงิน"
   ColumnName(COL.C_RENT_ORG_NAME) = "ศูนย์ฯ ผู้ให้เช่า"
   ColumnName(COL.C_RENTER_CODE) = "รหัสผู้เช่า"
   ColumnName(COL.C_RENTER_FULL_NAME) = "ชื่อผู้เช่า"
   ColumnName(COL.C_RENT_DOC_DESC) = "รายละเอียดสัญญาเช่า"
   ColumnName(COL.C_DOH_NO) = "หมายเลขเครื่องจักรกล"
   ColumnName(COL.C_RENT_MM_YYYY) = "ค่าเช่าประจำเดือน / ปี"
   ColumnName(COL.C_RENT_FROM_DATE) = "ค่าเช่าจากวันที่"
   ColumnName(COL.C_RENT_TO_DATE) = "ค่าเช่าถึงวันที่"
   ColumnName(COL.C_WORK_W) = "ชั่วโมงการทำงานรหัส W"
   ColumnName(COL.C_WORK_C) = "ชั่วโมงการทำงานรหัส C"
   ColumnName(COL.C_WORK_V) = "ชั่วโมงการทำงานรหัส V"
   ColumnName(COL.C_WORK_O) = "ชั่วโมงการทำงานรหัส O"
   ColumnName(COL.C_WORK_S) = "ชั่วโมงการทำงานรหัส S"
   ColumnName(COL.C_RENT_W_AMT) = "ค่าเช่างานตามหน้าที่ปกติ W"
   ColumnName(COL.C_RENT_C_AMT) = "ค่าเช่าฉุกเฉิน / สาธารณะ C"
   ColumnName(COL.C_RENT_V_AMT) = "ค่าเช่างานอื่นๆ ของกรม V"
   ColumnName(COL.C_RENT_O_AMT) = "ค่าเช่างานนอกกรม O"
   ColumnName(COL.C_RENT_S_AMT) = "ค่าเช่ารองาน S"
   ColumnName(COL.C_TOTAL_RENT) = "รวมค่าเช่า"
   ColumnName(COL.C_DRIVE_AMT) = "ค่าพนักงานขับ / ควบคุม"
   ColumnName(COL.C_FINE_AMT) = "ค่าปรับ"
   ColumnName(COL.C_CAL_RENT_STATUS) = "สถานะค่าเช่า"
   
   Set fmtCon = grdData.FmtConditions.Add(COL.C_RENTER_FULL_NAME + 1, jgexEqual, "รวม")
   fmtCon.FormatStyle.BackColor = &HBFFFFF
   fmtCon.FormatStyle.FontBold = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False
   Dim eERR As Enum_ErrorType
   
   If Not AccValidate_Org_Ex(mskOrg, txtOrgName, "ศูนย์ฯ ผู้ให้เช่า", True) Then
         mLock.UnlockUI
         mskOrg.SetFocus
         GoTo BEFORE_EXIT
   End If
      
   If Not AccValidate_Renter_Ex(cboRenterType, txtRenterCode, txtRenterName, lblRenter.Caption, , , False) Then
      mLock.UnlockUI
      If txtRenterCode.Visible And txtRenterCode.Enabled Then
         txtRenterCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If mskDate(1).Text = gConstMskDate Then mskDate(1).Text = mskDate(0).Text
   
   If Not AccValidate_Date_FromTo_Ex(mskDate(0), mskDate(1), lblDate(0).Caption, lblDate(0).Caption & " (ถึง)", True, True, , eERR) Then
      mLock.UnlockUI
      If eERR = ERR_TYPE_FROM Then
         If mskDate(0).Visible And mskDate(0).Enabled Then
            mskDate(0).SetFocus
         End If
      Else
         If mskDate(1).Visible And mskDate(1).Enabled Then
            mskDate(1).SetFocus
         End If
      End If
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function LoadData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim pData(COL.C_COUNT) As String
   Dim i As Long
   Dim cls As clsPipeData
   
   Dim sRENTER_ID As String
   Dim sSEND_DATE_FR As String
   Dim sSEND_DATE_TO As String
   Dim sINV_FLAG As String
   Dim sMonth As String
   
   Dim lngWORK_W As Long
   Dim lngWORK_C  As Long
   Dim lngWORK_V As Long
   Dim lngWORK_O As Long
   Dim lngWORK_S As Long
   Dim dblRENT_W_AMT As Double
   Dim dblRENT_C_AMT As Double
   Dim dblRENT_V_AMT As Double
   Dim dblRENT_O_AMT As Double
   Dim dblRENT_S_AMT As Double
   Dim dblTOTAL_RENT As Double
   Dim dblDRIVE_AMT As Double
   Dim dblFINE_AMT As Double

   LoadData = False
      
   sRENTER_ID = txtRenterCode.tag
   sSEND_DATE_FR = DateDMY2YMD(mskDate(0).Text)
   sSEND_DATE_TO = DateDMY2YMD(mskDate(1).Text)
   
   Select Case cboStatus.listindex
      Case 0
         sINV_FLAG = RENT_STATUS_A_CODE
      Case 1
         sINV_FLAG = RENT_STATUS_S_CODE
      Case Else
         sINV_FLAG = ""
   End Select
     
   If cboMonth.Text <> "" Then
      Call GetIndexOfCboMonth(cboMonth, sMonth)
      sMonth = Format$(val(sMonth), "00")
   End If
   
   mCArray.Clear
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "RENT_ORG_ID", mskOrg.tag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENTER_ID", sRENTER_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_MONTH", sMonth) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_YEAR", Trim(txtRentYear.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SEND_DATE_FR", sSEND_DATE_FR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SEND_DATE_TO", sSEND_DATE_TO) Then GoTo BEFORE_EXIT
   
   If sINV_FLAG <> "" Then If Not SASDAddVar(gSaSc, pSASD, "INV_FLAG", sINV_FLAG) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, "A2_SrhRentDtl", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   RowCount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))
   
   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, ColumnPipe, RowCount, COL.C_COUNT, rcode) Then
      GoTo BEFORE_EXIT
   End If
   
   Call cls.SetValue(COL.C_SEND_DATE, "SEND_DATE")
   Call cls.SetValue(COL.C_RENT_ORG_NAME, "RENT_ORG_NAME")
   Call cls.SetValue(COL.C_RENTER_CODE, "RENTER_CODE")
   Call cls.SetValue(COL.C_RENTER_FULL_NAME, "RENTER_FULL_NAME")
   Call cls.SetValue(COL.C_RENT_DOC_DESC, "RENT_DOC_DESC")
   Call cls.SetValue(COL.C_DOH_NO, "DOH_NO")
   Call cls.SetValue(COL.C_RENT_MM_YYYY, "RENT_MM_YYYY")
   Call cls.SetValue(COL.C_RENT_FROM_DATE, "RENT_FROM_DATE")
   Call cls.SetValue(COL.C_RENT_TO_DATE, "RENT_TO_DATE")
   Call cls.SetValue(COL.C_WORK_W, "WORK_W")
   Call cls.SetValue(COL.C_WORK_C, "WORK_C")
   Call cls.SetValue(COL.C_WORK_V, "WORK_V")
   Call cls.SetValue(COL.C_WORK_O, "WORK_O")
   Call cls.SetValue(COL.C_WORK_S, "WORK_S")
   Call cls.SetValue(COL.C_RENT_W_AMT, "RENT_W_AMT")
   Call cls.SetValue(COL.C_RENT_C_AMT, "RENT_C_AMT")
   Call cls.SetValue(COL.C_RENT_V_AMT, "RENT_V_AMT")
   Call cls.SetValue(COL.C_RENT_O_AMT, "RENT_O_AMT")
   Call cls.SetValue(COL.C_RENT_S_AMT, "RENT_S_AMT")
   Call cls.SetValue(COL.C_TOTAL_RENT, "TOTAL_RENT")
   Call cls.SetValue(COL.C_DRIVE_AMT, "DRIVE_AMT")
   Call cls.SetValue(COL.C_FINE_AMT, "FINE_AMT")
   Call cls.SetValue(COL.C_CAL_RENT_STATUS, "CAL_RENT_STATUS")
     
   For i = 0 To RowCount - 1
      pData(COL.C_NO) = i + 1
      pData(COL.C_SEND_DATE) = ThaiDate(cls.GetValue(COL.C_SEND_DATE))
      pData(COL.C_RENT_ORG_NAME) = cls.GetValue(COL.C_RENT_ORG_NAME)
      pData(COL.C_RENTER_CODE) = cls.GetValue(COL.C_RENTER_CODE)
      pData(COL.C_RENTER_FULL_NAME) = cls.GetValue(COL.C_RENTER_FULL_NAME)
      pData(COL.C_RENT_DOC_DESC) = cls.GetValue(COL.C_RENT_DOC_DESC)
      pData(COL.C_DOH_NO) = Format_Machine(cls.GetValue(COL.C_DOH_NO))
      pData(COL.C_RENT_MM_YYYY) = cls.GetValue(COL.C_RENT_MM_YYYY)
      pData(COL.C_RENT_FROM_DATE) = ThaiDate(cls.GetValue(COL.C_RENT_FROM_DATE))
      pData(COL.C_RENT_TO_DATE) = ThaiDate(cls.GetValue(COL.C_RENT_TO_DATE))
      pData(COL.C_WORK_W) = cls.GetValue(COL.C_WORK_W)
      pData(COL.C_WORK_C) = cls.GetValue(COL.C_WORK_C)
      pData(COL.C_WORK_V) = cls.GetValue(COL.C_WORK_V)
      pData(COL.C_WORK_O) = cls.GetValue(COL.C_WORK_O)
      pData(COL.C_WORK_S) = cls.GetValue(COL.C_WORK_S)
      pData(COL.C_RENT_W_AMT) = Format_Money(cls.GetValue(COL.C_RENT_W_AMT))
      pData(COL.C_RENT_C_AMT) = Format_Money(cls.GetValue(COL.C_RENT_C_AMT))
      pData(COL.C_RENT_V_AMT) = Format_Money(cls.GetValue(COL.C_RENT_V_AMT))
      pData(COL.C_RENT_O_AMT) = Format_Money(cls.GetValue(COL.C_RENT_O_AMT))
      pData(COL.C_RENT_S_AMT) = Format_Money(cls.GetValue(COL.C_RENT_S_AMT))
      pData(COL.C_TOTAL_RENT) = Format_Money(cls.GetValue(COL.C_TOTAL_RENT))
      pData(COL.C_DRIVE_AMT) = Format_Money(cls.GetValue(COL.C_DRIVE_AMT))
      pData(COL.C_FINE_AMT) = Format_Money(cls.GetValue(COL.C_FINE_AMT))
      pData(COL.C_CAL_RENT_STATUS) = cls.GetValue(COL.C_CAL_RENT_STATUS)
      
      lngWORK_W = lngWORK_W + val(pData(COL.C_WORK_W))
      lngWORK_C = lngWORK_C + val(pData(COL.C_WORK_C))
      lngWORK_V = lngWORK_V + val(pData(COL.C_WORK_V))
      lngWORK_O = lngWORK_O + val(pData(COL.C_WORK_O))
      lngWORK_S = lngWORK_S + val(pData(COL.C_WORK_S))
      dblRENT_W_AMT = dblRENT_W_AMT + CDbl(Unformat_Money(pData(COL.C_RENT_W_AMT)))
      dblRENT_C_AMT = dblRENT_C_AMT + CDbl(Unformat_Money(pData(COL.C_RENT_C_AMT)))
      dblRENT_V_AMT = dblRENT_V_AMT + CDbl(Unformat_Money(pData(COL.C_RENT_V_AMT)))
      dblRENT_O_AMT = dblRENT_O_AMT + CDbl(Unformat_Money(pData(COL.C_RENT_O_AMT)))
      dblRENT_S_AMT = dblRENT_S_AMT + CDbl(Unformat_Money(pData(COL.C_RENT_S_AMT)))
      dblTOTAL_RENT = dblTOTAL_RENT + CDbl(Unformat_Money(pData(COL.C_TOTAL_RENT)))
      dblDRIVE_AMT = dblDRIVE_AMT + CDbl(Unformat_Money(pData(COL.C_DRIVE_AMT)))
      dblFINE_AMT = dblFINE_AMT + CDbl(Unformat_Money(pData(COL.C_FINE_AMT)))
      
      If pData(COL.C_CAL_RENT_STATUS) = RENT_STATUS_A_CODE Then
         pData(COL.C_CAL_RENT_STATUS) = RENT_STATUS_A_NAME
      ElseIf pData(COL.C_CAL_RENT_STATUS) = RENT_STATUS_S_CODE Then
         pData(COL.C_CAL_RENT_STATUS) = RENT_STATUS_S_NAME
      End If
      
      If val(pData(COL.C_WORK_W)) = 0 Then
         pData(COL.C_WORK_W) = "-"
      End If
      
      If val(pData(COL.C_WORK_C)) = 0 Then
         pData(COL.C_WORK_C) = "-"
      End If
      
      If val(pData(COL.C_WORK_V)) = 0 Then
         pData(COL.C_WORK_V) = "-"
      End If
      
      If val(pData(COL.C_WORK_O)) = 0 Then
         pData(COL.C_WORK_O) = "-"
      End If
      
      If val(pData(COL.C_WORK_S)) = 0 Then
         pData(COL.C_WORK_S) = "-"
      End If
      
      mCArray.Add pData
   Next i
   
   
   pData(COL.C_NO) = ""
   pData(COL.C_SEND_DATE) = ""
   pData(COL.C_RENT_ORG_NAME) = ""
   pData(COL.C_RENTER_CODE) = ""
   pData(COL.C_RENTER_FULL_NAME) = "รวม"
   pData(COL.C_RENT_DOC_DESC) = ""
   pData(COL.C_DOH_NO) = ""
   pData(COL.C_RENT_MM_YYYY) = ""
   pData(COL.C_RENT_FROM_DATE) = ""
   pData(COL.C_RENT_TO_DATE) = ""
   
   If lngWORK_W = 0 Then
      pData(COL.C_WORK_W) = "-"
   Else
      pData(COL.C_WORK_W) = str(lngWORK_W)
   End If
   
   If lngWORK_C = 0 Then
      pData(COL.C_WORK_C) = "-"
   Else
      pData(COL.C_WORK_C) = str(lngWORK_C)
   End If
   
   If lngWORK_V = 0 Then
      pData(COL.C_WORK_V) = "-"
   Else
      pData(COL.C_WORK_V) = str(lngWORK_V)
   End If
   
   If lngWORK_O = 0 Then
      pData(COL.C_WORK_O) = "-"
   Else
      pData(COL.C_WORK_O) = str(lngWORK_O)
   End If
   
   If lngWORK_S = 0 Then
      pData(COL.C_WORK_S) = "-"
   Else
      pData(COL.C_WORK_S) = str(lngWORK_S)
   End If
   
   pData(COL.C_RENT_W_AMT) = Format_Money(str(dblRENT_W_AMT))
   pData(COL.C_RENT_C_AMT) = Format_Money(str(dblRENT_C_AMT))
   pData(COL.C_RENT_V_AMT) = Format_Money(str(dblRENT_V_AMT))
   pData(COL.C_RENT_O_AMT) = Format_Money(str(dblRENT_O_AMT))
   pData(COL.C_RENT_S_AMT) = Format_Money(str(dblRENT_S_AMT))
   pData(COL.C_TOTAL_RENT) = Format_Money(str(dblTOTAL_RENT))
   pData(COL.C_DRIVE_AMT) = Format_Money(str(dblDRIVE_AMT))
   pData(COL.C_FINE_AMT) = Format_Money(str(dblFINE_AMT))
   pData(COL.C_CAL_RENT_STATUS) = ""

   mCArray.Add pData
  
   LoadData = True

BEFORE_EXIT:
   mCGridEx.Rebind
   Set cls = Nothing
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function


Private Sub cboMonth_Click()
On Error GoTo ErrHandle

   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboMonth_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboRenterType_Click()
On Error GoTo ErrHandle

   txtRenterCode.Text = ""
   txtRenterCode.tag = ""
   txtRenterName.Text = ""
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboRenterType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboStatus_Click()
On Error GoTo ErrHandle

   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboStatus_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkToFile_Click()
On Error GoTo ErrHandle

   If chkToFile.value = Checked Then
      cmdExport.Enabled = True
      cmdToFile.Enabled = True
      txtToFile.Locked = False
      txtToFile.Text = gAppPathReport & SCREEN_ID & ".csv"
   Else
      cmdExport.Enabled = False
      cmdToFile.Enabled = False
      txtToFile.Text = ""
      txtToFile.Locked = True
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkToFile_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle

   Call ClearCondition
   Call ClearGrid
   
   If cboRenterType.Visible And cboRenterType.Enabled Then
      cboRenterType.SetFocus
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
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

Private Sub cmdExport_Click()
On Error GoTo ErrHandle
Dim FileName As String
   If Not mLock.LockUI Then
      Exit Sub
   End If

   
   If chkToFile.value Then
      FileName = Trim$(txtToFile.Text)

      If Not ExportFile.ExportFile(FileName, ColumnName, mCArray) Then GoTo BEFORE_EXIT
      MsgBox "นำลงไฟล์เรียบร้อยแล้ว", vbOKOnly, MSG_TITLE_INFORMATION

   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdExport_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrg_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not OnCmdOrgClick(mskOrg, txtOrgName) Then
      GoTo BEFORE_EXIT
   End If
   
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

Private Sub cmdRenter_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not OnCmdRenterClick(txtRenterCode, txtRenterName, cboRenterType) Then
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdRenter_Click")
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

   If Not ValidateData Then
      GoTo BEFORE_EXIT
   End If
   
   If Not LoadData Then
      mLock.UnlockUI
      If cboRenterType.Visible And cboRenterType.Enabled Then
         cboRenterType.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   grdData.TabStop = True
   chkToFile.Enabled = True
   
   mLock.UnlockUI
   If grdData.Visible And grdData.Enabled Then
      grdData.SetFocus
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

'==================================== Event ====================================

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New ClsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call initGrid
   Call SetProperty
   Call SetTabIndex
   Call InitData
       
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
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'==================================== Button ====================================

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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCArray = Nothing
   Set mCGridEx = Nothing
   Set frmACCS238 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle

   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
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

Private Sub mskOrg_Change()
On Error GoTo ErrHandle

   mskOrg.tag = ""
   txtOrgName.Text = ""
   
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

Private Sub mskOrg_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskOrg)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   Dim cls As clsOrg
   Set cls = New clsOrg
   
   If Not GetOrg_Acc(cls, mskOrg) Then
      GoTo BEFORE_EXIT
   End If
   
   mskOrg.Text = cls.org_fullcode
   mskOrg.tag = cls.org_id
   txtOrgName.Text = cls.org_name
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRenterCode_Change()
On Error GoTo ErrHandle

   txtRenterCode.tag = ""
   txtRenterName.Text = ""
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRenterCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRenterCode_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtRenterCode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRenterCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRenterCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim cls As clsRenter
   Set cls = New clsRenter
   
   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If Not AccGetRenter(cboRenterType, txtRenterCode, txtRenterName, cls) Then
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   Set cls = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRenterCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRentYear_Change()
On Error GoTo ErrHandle

   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRentYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


