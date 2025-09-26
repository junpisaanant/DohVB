VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form frmACCS244 
   BackColor       =   &H80000014&
   BorderStyle     =   0  'None
   ClientHeight    =   7590
   ClientLeft      =   60
   ClientTop       =   240
   ClientWidth     =   12330
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7590
   ScaleWidth      =   12330
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame fraTofile 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   585
      Left            =   1500
      TabIndex        =   20
      Top             =   6480
      Width           =   6645
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Height          =   345
         Left            =   6120
         TabIndex        =   22
         Top             =   150
         Width           =   375
      End
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File :"
         Height          =   285
         Left            =   120
         TabIndex        =   21
         Top             =   210
         Width           =   1095
      End
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1230
         TabIndex        =   23
         Top             =   180
         Width           =   4845
         _ExtentX        =   8546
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
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10335
      TabIndex        =   19
      Top             =   6600
      Width           =   1335
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "นำลงไฟล์"
      Height          =   375
      Left            =   0
      TabIndex        =   18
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
         Height          =   1845
         Index           =   0
         Left            =   90
         TabIndex        =   1
         Top             =   150
         Width           =   11535
         Begin VB.ComboBox cboMapping 
            Height          =   315
            Left            =   6435
            Style           =   2  'Dropdown List
            TabIndex        =   30
            Top             =   1358
            Width           =   4965
         End
         Begin VB.ComboBox cboStatus 
            Height          =   315
            Left            =   7755
            Style           =   2  'Dropdown List
            TabIndex        =   28
            Top             =   645
            Width           =   1815
         End
         Begin MSMask.MaskEdBox mskOrg 
            Height          =   315
            Left            =   1635
            TabIndex        =   26
            Top             =   645
            Width           =   705
            _ExtentX        =   1244
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   0
            Left            =   2760
            Style           =   1  'Graphical
            TabIndex        =   7
            TabStop         =   0   'False
            Top             =   1365
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   1
            Left            =   4560
            Style           =   1  'Graphical
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   1365
            Width           =   375
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   10140
            TabIndex        =   5
            Top             =   720
            Width           =   1260
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   10140
            TabIndex        =   4
            Top             =   270
            Width           =   1260
         End
         Begin VB.ComboBox cboType 
            Height          =   315
            Left            =   1635
            Style           =   2  'Dropdown List
            TabIndex        =   3
            Top             =   1005
            Width           =   4485
         End
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   320
            Left            =   2325
            TabIndex        =   2
            Top             =   642
            Width           =   375
         End
         Begin EMS.SmartTextBox txtRcpNo 
            Height          =   315
            Left            =   7755
            TabIndex        =   8
            Top             =   270
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   556
            Alignment       =   2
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   1
            Left            =   3435
            TabIndex        =   9
            Top             =   1365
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
            Index           =   0
            Left            =   1635
            TabIndex        =   10
            Top             =   1365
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
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Left            =   2715
            TabIndex        =   11
            TabStop         =   0   'False
            Top             =   645
            Width           =   3375
            _ExtentX        =   5953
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
         Begin EMS.SmartTextBox txtYear 
            Height          =   315
            Left            =   1635
            TabIndex        =   25
            Top             =   270
            Width           =   675
            _ExtentX        =   1191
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
         Begin EMS.SmartTextBox txtJrBgYear 
            Height          =   315
            Left            =   4575
            TabIndex        =   31
            Top             =   270
            Width           =   675
            _ExtentX        =   1191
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
         Begin VB.Label lblJrBgYear 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ปีงบประมาณที่ลงบัญชี"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   2955
            TabIndex        =   32
            Top             =   330
            Width           =   1485
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "สถานะ Mapping"
            Height          =   195
            Left            =   5160
            TabIndex        =   29
            Top             =   1425
            Width           =   1185
         End
         Begin VB.Label lblStatus 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "สถานะ"
            Height          =   195
            Left            =   7215
            TabIndex        =   27
            Top             =   705
            Width           =   465
         End
         Begin VB.Label lblYear 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ปีงบประมาณที่รับเงิน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   150
            TabIndex        =   24
            Top             =   330
            Width           =   1440
         End
         Begin VB.Label lblEndDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึง"
            Height          =   195
            Left            =   3215
            TabIndex        =   16
            Top             =   1425
            Width           =   180
         End
         Begin VB.Label lblStartDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่ใบเสร็จรับเงิน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   270
            TabIndex        =   15
            Top             =   1425
            Width           =   1320
         End
         Begin VB.Label lblInvoice 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่ใบเสร็จรับเงิน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6315
            TabIndex        =   14
            Top             =   330
            Width           =   1365
         End
         Begin VB.Label lblType 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประเภทรายรับ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   570
            TabIndex        =   13
            Top             =   1065
            Width           =   1020
         End
         Begin VB.Label lblDivision 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "หน่วยงาน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   900
            TabIndex        =   12
            Top             =   705
            Width           =   690
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   4365
         Left            =   90
         TabIndex        =   17
         Top             =   2025
         Width           =   11520
         _ExtentX        =   20320
         _ExtentY        =   7699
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
         FormatStyle(1)  =   "frmACCS244.frx":0000
         FormatStyle(2)  =   "frmACCS244.frx":015C
         FormatStyle(3)  =   "frmACCS244.frx":020C
         FormatStyle(4)  =   "frmACCS244.frx":02C0
         FormatStyle(5)  =   "frmACCS244.frx":0398
         FormatStyle(6)  =   "frmACCS244.frx":0450
         FormatStyle(7)  =   "frmACCS244.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS244.frx":0550
      End
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   8220
      Top             =   6600
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
End
Attribute VB_Name = "frmACCS244"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmACCS244"
Private Const SCREEN_ID = "ACCS244"
Private Const TITLE_NAME = "สืบค้นข้อมูลใบเสร็จรับเงิน"

Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private mLock As ClsLockUI
Private mErrCode As Long
Private clsRpt As clsPrintGrid

'########################### REVENUE_TYPE ###########################
Private Const REVENUE_TYPE_A20 = 1
Private Const REVENUE_TYPE_A21 = 2
Private Const REVENUE_TYPE_A22 = 3
Private Const REVENUE_TYPE_A23 = 4
Private Const REVENUE_TYPE_A38 = 19
Private Const REVENUE_TYPE_A39 = 20
Private Const REVENUE_TYPE_A24 = 5
Private Const REVENUE_TYPE_A25 = 6
Private Const REVENUE_TYPE_A26 = 7
Private Const REVENUE_TYPE_A27 = 8
Private Const REVENUE_TYPE_A28 = 9
Private Const REVENUE_TYPE_A36 = 17
Private Const REVENUE_TYPE_A37 = 18
Private Const REVENUE_TYPE_A29 = 10
Private Const REVENUE_TYPE_A30 = 11
Private Const REVENUE_TYPE_A31 = 12
Private Const REVENUE_TYPE_A32 = 13
Private Const REVENUE_TYPE_A33 = 14
Private Const REVENUE_TYPE_A42 = 23
Private Const REVENUE_TYPE_A43 = 24
Private Const REVENUE_TYPE_A40 = 21

Private Const REVENUE_TYPE_DESC_A20 = "ค่าเช่าเครื่องจักรกล (งานบำรุง)"
Private Const REVENUE_TYPE_DESC_A21 = "ค่าเช่าเครื่องจักรกล (งานก่อสร้าง)"
Private Const REVENUE_TYPE_DESC_A22 = "ค่าขายทอดตลาด เครื่องจักรกล"
Private Const REVENUE_TYPE_DESC_A23 = "ค่าขายทอดตลาด พัสดุชำรุด"
Private Const REVENUE_TYPE_DESC_A38 = "ค่าขายทอดตลาด ครุภัณฑ์สำนักงาน"
Private Const REVENUE_TYPE_DESC_A39 = "ค่าขายทอดตลาด อาคาร / สำนักงาน"
Private Const REVENUE_TYPE_DESC_A43 = "ค่าขายทอดตลาด ครุภัณฑ์สำรวจ"
Private Const REVENUE_TYPE_DESC_A24 = "ค่าอุบัติเหตุ (ชดใช้ค่าเสียหาย)"
Private Const REVENUE_TYPE_DESC_A25 = "ค่าปรับผิดสัญญา"
Private Const REVENUE_TYPE_DESC_A26 = "รายได้เบ็ดเตล็ดอื่นๆ"
Private Const REVENUE_TYPE_DESC_A33 = "ดอกเบี้ยเงินฝากธนาคาร"
Private Const REVENUE_TYPE_DESC_A27 = "เงินหลักประกันสู้ราคาขายทอดตลาด เครื่องจักรกล"
Private Const REVENUE_TYPE_DESC_A28 = "เงินหลักประกันสู้ราคาขายทอดตลาด พัสดุชำรุด"
Private Const REVENUE_TYPE_DESC_A36 = "เงินหลักประกันสู้ราคาขายทอดตลาด ครุภัณฑ์สำนักงาน"
Private Const REVENUE_TYPE_DESC_A37 = "เงินหลักประกันสู้ราคาขายทอดตลาด อาคาร  / สำนักงาน"
Private Const REVENUE_TYPE_DESC_A42 = "เงินหลักประกันสู้ราคาขายทอดตลาด ครุภัณฑ์สำรวจ"
Private Const REVENUE_TYPE_DESC_A29 = "เงินประกันสัญญาอื่นๆ"
Private Const REVENUE_TYPE_DESC_A30 = "เงินประกันตัวลูกจ้าง"
Private Const REVENUE_TYPE_DESC_A31 = "ส่งคืนเงินยืมทดรองจ่าย"
Private Const REVENUE_TYPE_DESC_A32 = "ส่งคืนเงินค่าจ้างชั่วคราว / ค่าครองชีพพิเศษ"
Private Const REVENUE_TYPE_DESC_A40 = "ส่งคืนเงินประเภทอื่น ๆ เช่น เงินประกันสังคม"

'#################################################################

Private mRevenueTypeId() As String
Private ColumnName() As String

Private Enum COL
   C_NO
   C_ORG_NAME
   C_RCP_DATE
   C_RCP_NO
   C_JR_BUDGET_YEAR
   C_DISPENSER_NAME
   C_RCP_DESC
   C_REF_DOC_NO
   C_RCP_AMT
   C_RECEIVE_DATE
   C_JR_RCP_BG_YEAR
   C_GF10_NO
   C_GF15_NO
   C_STATUS
   C_CANCEL_REASON
   C_SEND_REMERK
   C_ORDER_NO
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

Private Sub SetProperty()
On Error GoTo ErrHandle

   txtYear.Enabled = True
   txtYear.TabStop = True
   txtYear.alignment = vbCenter
   txtYear.InputStyle = eNumberOnly
   txtYear.MaxLength = 4
   txtYear.MaxValue = 0
   
   mskOrg.Enabled = True
   mskOrg.TabStop = True
   mskOrg.Mask = gConstOrg
   
   cmdOrg.TabStop = True
   
   txtOrgName.Enabled = False
   txtOrgName.TabStop = False
   txtOrgName.alignment = vbLeftJustify
   
   txtRcpNo.Enabled = True
   txtRcpNo.TabStop = True
   txtRcpNo.alignment = vbLeftJustify
   txtRcpNo.InputStyle = eNormal
   txtRcpNo.MaxLength = 20
   txtRcpNo.MaxValue = 0
   
   cboType.Enabled = True
   cboType.TabStop = True
   
   mskDate(0).Mask = gConstMskDateFormat
   mskDate(0).Enabled = True
   mskDate(0).TabStop = True
   cmdDate(0).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(0).TabStop = True
   
   mskDate(1).Mask = gConstMskDateFormat
   mskDate(1).Enabled = True
   mskDate(1).TabStop = True
   cmdDate(1).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(1).TabStop = True
   
   cmdSearch.TabStop = True
   cmdClear.TabStop = True
   grdData.TabStop = False
   chkToFile.TabStop = True
   txtTofile.TabStop = True
   cmdToFile.TabStop = True
   cmdExit.TabStop = True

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
   txtYear.TabIndex = Index
   Index = Index + 1
   txtJrBgYear.TabIndex = Index
   Index = Index + 1
   mskOrg.TabIndex = Index
   Index = Index + 1
   cmdOrg.TabIndex = Index
   Index = Index + 1
   txtOrgName.TabIndex = Index
   Index = Index + 1
   cboType.TabIndex = Index
   Index = Index + 1
   cboMapping.TabIndex = Index
   Index = Index + 1
   txtRcpNo.TabIndex = Index
   Index = Index + 1
   mskDate(0).TabIndex = Index
   Index = Index + 1
   cmdDate(0).TabIndex = Index
   Index = Index + 1
   mskDate(1).TabIndex = Index
   Index = Index + 1
   cmdDate(1).TabIndex = Index
   Index = Index + 1
   cboStatus.TabIndex = Index
   Index = Index + 1
   cmdSearch.TabIndex = Index
   Index = Index + 1
   cmdClear.TabIndex = Index
   Index = Index + 1
   grdData.TabIndex = Index
   Index = Index + 1
   cmdPrint.TabIndex = Index
   Index = Index + 1
   chkToFile.TabIndex = Index
   Index = Index + 1
   txtTofile.TabIndex = Index
   Index = Index + 1
   cmdToFile.TabIndex = Index
   Index = Index + 1
   cmdExit.TabIndex = Index

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabindex")
   err.Raise gErrhandler.LastErrNo, "SetTabindex", gErrhandler.LastErrMsg
End Sub

Private Sub InitData()
On Error GoTo ErrHandle

   Call InitForm_Style(Me, True, True, True)
   
   Call GetCboRevenueType
   
   cboStatus.Clear
   cboStatus.AddItem ACTIVE_NAME
   cboStatus.AddItem CANCEL_NAME
   cboStatus.AddItem "ทั้งหมด"
   cboStatus.listindex = 2
   
   cboMapping.Clear
   cboMapping.AddItem "ทั้งหมด"
   cboMapping.AddItem "อ้างอิงใบแจ้งหนี้"
   cboMapping.AddItem "ไม่อ้างอิงใบแจ้งหนี้ ทั้งที่ Mapping แล้ว และยังไม่มีการ Mapping"
   cboMapping.AddItem "ไม่อ้างอิงใบแจ้งหนี้ และ Mapping แล้ว"
   cboMapping.AddItem "ไม่อ้างอิงใบแจ้งหนี้ และยังไม่มีการ Mapping"
   cboMapping.listindex = 0
   
   mskDate(0).Text = gConstMskDate
   mskDate(1).Text = gConstMskDate
   
   txtYear.Text = gUser.Default_Budget_Year
   mskOrg.Text = Format_Org(gUser.org_fullcode)
   mskOrg.tag = gUser.ORG_ID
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
Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray
Set clsRpt = New clsPrintGrid

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยงานผู้บันทึก", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ใบเสร็จรับเงิน", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบเสร็จรับเงิน", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบฯ ที่ลงบัญชี", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ได้รับเงินจาก", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชำระค่า", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เอกสารอ้างอิงเลขที่", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ชำระ", 5, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เงินเข้าคลัง", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบฯ ที่เงินเข้าคลัง", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ GF10", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ GF15", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สาเหตุของการยกเลิกใบเสร็จ", 7, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุ", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ORDER_NO", 0, jgexAlignLeft, , , False)
  
   m_TotalWidth = 31
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   
'   clsRpt.ColumnFormat = "2|5|4|4|4|6|6|5|5|5|5|5|4|7|6"
   
   Call mCArray.Init(COL.C_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   ReDim ColumnName(COL.C_COUNT) As String
   ColumnName(COL.C_NO) = "ลำดับที่"
   ColumnName(COL.C_ORG_NAME) = "หน่วยงานผู้บันทึก"
   ColumnName(COL.C_RCP_DATE) = "วันที่ใบเสร็จรับเงิน"
   ColumnName(COL.C_RCP_NO) = "เลขที่ใบเสร็จรับเงิน"
   ColumnName(COL.C_JR_BUDGET_YEAR) = "ปีงบฯ ที่ลงบัญชี"
   ColumnName(COL.C_DISPENSER_NAME) = "ได้รับเงินจาก"
   ColumnName(COL.C_RCP_DESC) = "ชำระค่า"
   ColumnName(COL.C_REF_DOC_NO) = "เอกสารอ้างอิงเลขที่"
   ColumnName(COL.C_RCP_AMT) = "จำนวนเงินที่ชำระ"
   ColumnName(COL.C_RECEIVE_DATE) = "วันที่เงินเข้าคลัง"
   ColumnName(COL.C_JR_RCP_BG_YEAR) = "ปีงบฯ ที่เงินเข้าคลัง"
   ColumnName(COL.C_GF10_NO) = "เลขที่ GF10"
   ColumnName(COL.C_GF15_NO) = "เลขที่ GF15"
   ColumnName(COL.C_STATUS) = "สถานะ"
   ColumnName(COL.C_CANCEL_REASON) = "สาเหตุของการยกเลิกใบเสร็จ"
   ColumnName(COL.C_SEND_REMERK) = "หมายเหตุ"
  
   
   Dim fmtCon As JSFmtConditions
   Set fmtCon = grdData.FmtConditions
   With fmtCon
      With .Add(COL.C_ORDER_NO + 1, jgexEqual, "2").FormatStyle
         .BackColor = &HC0FFFF
         .FontBold = True
         .TextAlignment = jgexAlignRight
      End With
      With .Add(COL.C_ORDER_NO + 1, jgexEqual, "3").FormatStyle
         .BackColor = &HC0E0FF
         .FontBold = True
         .TextAlignment = jgexAlignRight
      End With
   End With

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub GetCboRevenueType()
On Error GoTo ErrHandle

   Dim i As Integer
    
   cboType.AddItem "ทั้งหมด"
   cboType.AddItem REVENUE_TYPE_DESC_A20
   cboType.AddItem REVENUE_TYPE_DESC_A21
   cboType.AddItem REVENUE_TYPE_DESC_A22
   cboType.AddItem REVENUE_TYPE_DESC_A23
   cboType.AddItem REVENUE_TYPE_DESC_A38
   cboType.AddItem REVENUE_TYPE_DESC_A39
   cboType.AddItem REVENUE_TYPE_DESC_A43
   cboType.AddItem REVENUE_TYPE_DESC_A24
   cboType.AddItem REVENUE_TYPE_DESC_A25
   cboType.AddItem REVENUE_TYPE_DESC_A26
   cboType.AddItem REVENUE_TYPE_DESC_A27
   cboType.AddItem REVENUE_TYPE_DESC_A28
   cboType.AddItem REVENUE_TYPE_DESC_A36
   cboType.AddItem REVENUE_TYPE_DESC_A37
   cboType.AddItem REVENUE_TYPE_DESC_A42
   cboType.AddItem REVENUE_TYPE_DESC_A29
   cboType.AddItem REVENUE_TYPE_DESC_A30
   cboType.AddItem REVENUE_TYPE_DESC_A31
   cboType.AddItem REVENUE_TYPE_DESC_A32
   cboType.AddItem REVENUE_TYPE_DESC_A33
   cboType.AddItem REVENUE_TYPE_DESC_A40
   cboType.listindex = 0
 
   ReDim mRevenueTypeId(0 To cboType.ListCount - 1) As String
   
   For i = 0 To cboType.ListCount - 1
      mRevenueTypeId(i) = i
   Next i
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetCboRevenueType")
   err.Raise gErrhandler.LastErrNo, "GetCboRevenueType", gErrhandler.LastErrMsg
End Sub

Private Sub ClearCondition()
On Error GoTo ErrHandle

   txtYear.Text = gUser.Default_Budget_Year
   mskOrg.Text = Format_Org(gUser.org_fullcode)
   mskOrg.tag = gUser.ORG_ID
   txtOrgName.Text = gUser.org_name
   txtRcpNo.Text = ""
   txtJrBgYear.Text = ""
   cboType.listindex = 0
   cboMapping.listindex = 0
   mskDate(0).Text = gConstMskDate
   mskDate(1).Text = gConstMskDate
   cboStatus.listindex = 2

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
   
   cmdPrint.Enabled = False
   chkToFile.value = vbUnchecked
   txtTofile.Text = ""
   chkToFile.Enabled = False
   cmdToFile.Enabled = False
   txtTofile.Locked = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False
   
   Dim eERR As Enum_ErrorType
   
   If Not AccValidate_Lengh(txtYear.Text, lblYear.Caption, 4, 4, True) Then
      mLock.UnlockUI
      If txtYear.Visible And txtYear.Enabled Then
         txtYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtJrBgYear.Text, lblJrBgYear.Caption, 4, 4, False) Then
      mLock.UnlockUI
      If txtJrBgYear.Visible And txtJrBgYear.Enabled Then
         txtJrBgYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Org_Ex(mskOrg, txtOrgName, "หน่วยงานผู้บันทึก", False) Then
      mLock.UnlockUI
      If mskOrg.Visible And mskOrg.Enabled Then
         mskOrg.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_FromTo_Ex(mskDate(0), mskDate(1), "วันที่บันทึกใบเสร็จรับเงินจาก", "วันที่บันทึกใบเสร็จรับเงินถึง", False, False, False, eERR) Then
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
   Dim pdata(COL.C_COUNT) As String
   Dim i As Long
   Dim cls As clsPipeData
   
   Dim sBUDGET_YEAR As String
   Dim sORG_ID As String
   Dim sRCP_NO As String
   Dim sRCP_DATE_FR As String
   Dim sRCP_DATE_TO As String
   Dim sRevenueTypeID As String
   Dim sSTATUS As String
   Dim sMappingFlag As String
   Dim gStatus As String
   
   Dim clsSum As New clsSummation
   Dim strLastOrg As String
   
   LoadData = False
   
   sBUDGET_YEAR = txtYear.Text
   sORG_ID = mskOrg.tag
   sRCP_NO = txtRcpNo.Text
   sRCP_DATE_FR = DateDMY2YMD(mskDate(0).Text)
   sRCP_DATE_TO = DateDMY2YMD(mskDate(1).Text)
         
   Select Case cboType.listindex
      Case 0:   sRevenueTypeID = ""
      Case 1:   sRevenueTypeID = REVENUE_TYPE_A20
      Case 2:   sRevenueTypeID = REVENUE_TYPE_A21
      Case 3:   sRevenueTypeID = REVENUE_TYPE_A22
      Case 4:   sRevenueTypeID = REVENUE_TYPE_A23
      Case 5:   sRevenueTypeID = REVENUE_TYPE_A38
      Case 6:   sRevenueTypeID = REVENUE_TYPE_A39
      Case 7:   sRevenueTypeID = REVENUE_TYPE_A43
      Case 8:   sRevenueTypeID = REVENUE_TYPE_A24
      Case 9:   sRevenueTypeID = REVENUE_TYPE_A25
      Case 10:   sRevenueTypeID = REVENUE_TYPE_A26
      Case 11:  sRevenueTypeID = REVENUE_TYPE_A27
      Case 12:  sRevenueTypeID = REVENUE_TYPE_A28
      Case 13:  sRevenueTypeID = REVENUE_TYPE_A36
      Case 14:  sRevenueTypeID = REVENUE_TYPE_A37
      Case 15:  sRevenueTypeID = REVENUE_TYPE_A42
      Case 16:  sRevenueTypeID = REVENUE_TYPE_A29
      Case 17:  sRevenueTypeID = REVENUE_TYPE_A30
      Case 18:  sRevenueTypeID = REVENUE_TYPE_A31
      Case 19:  sRevenueTypeID = REVENUE_TYPE_A32
      Case 20:  sRevenueTypeID = REVENUE_TYPE_A33
      Case 21:  sRevenueTypeID = REVENUE_TYPE_A40
      Case Else
         sRevenueTypeID = ""
   End Select
   
   Select Case cboMapping.listindex
      Case 1
         sMappingFlag = "A"  ' แบบอ้างอิงใบแจ้งหนี้
      Case 2
         sMappingFlag = "B"   'ไม่อ้างอิงใบแจ้งหนี้ ทั้งที่ Mapping แล้ว และยังไม่มีการ Mapping
      Case 3
         sMappingFlag = "C"   ' mapping แล้ว
      Case 4
         sMappingFlag = "D"    ' ยังไม่ mapping
      Case Else
         sMappingFlag = ""
   End Select
   
   Select Case cboStatus.listindex
      Case 0
         sSTATUS = ACTIVE_CODE
      Case 1
         sSTATUS = CANCEL_CODE
      Case Else
         sSTATUS = ""
   End Select

   mCArray.Clear
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", sORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REVENUE_TYPE_ID", sRevenueTypeID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "MAPPING_FLAG", sMappingFlag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RCP_NO", sRCP_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "JR_BUDGET_YEAR", Trim$(txtJrBgYear.Text)) Then GoTo BEFORE_EXIT
   
   If sRCP_DATE_FR <> gConstMskDate Then
      If Not SASDAddVar(gSaSc, pSASD, "RCP_DATE_FR", sRCP_DATE_FR) Then GoTo BEFORE_EXIT
   End If
   
   If sRCP_DATE_TO <> gConstMskDate Then
      If Not SASDAddVar(gSaSc, pSASD, "RCP_DATE_TO", sRCP_DATE_TO) Then GoTo BEFORE_EXIT
   End If
    
   If Not SASDAddVar(gSaSc, pSASD, "STATUS", sSTATUS) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, "A2_SrhReceipt", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   RowCount = val(SASDGetValue(gSaSc, rcode, row_count))

   Call clsSum.Init(COL.C_COUNT)
   Set cls = New clsPipeData
   With cls
      If Not .Init(gSaSc, ColumnPipe, RowCount, COL.C_COUNT, rcode) Then
         GoTo BEFORE_EXIT
      End If
      
      Call .SetValue(COL.C_ORG_NAME, "ORG_NAME")
      Call .SetValue(COL.C_RCP_DATE, "RCP_DATE")
      Call .SetValue(COL.C_RCP_NO, "RCP_NO")
      Call .SetValue(COL.C_JR_BUDGET_YEAR, "JR_BUDGET_YEAR")
      Call .SetValue(COL.C_DISPENSER_NAME, "DISPENSER_NAME")
      Call .SetValue(COL.C_RCP_DESC, "RCP_DESC")
      Call .SetValue(COL.C_REF_DOC_NO, "REF_DOC_NO")
      Call .SetValue(COL.C_RCP_AMT, "RCP_AMT")
      Call .SetValue(COL.C_RECEIVE_DATE, "RECEIVE_DATE")
      Call .SetValue(COL.C_JR_RCP_BG_YEAR, "JR_RCP_BG_YEAR")
      Call .SetValue(COL.C_GF10_NO, "GF10_NO")
      Call .SetValue(COL.C_GF15_NO, "GF15_NO")
      Call .SetValue(COL.C_STATUS, "STATUS")
      Call .SetValue(COL.C_CANCEL_REASON, "CANCEL_REASON")
      Call .SetValue(COL.C_SEND_REMERK, "SEND_REMERK")
   
      For i = 0 To RowCount - 1
         pdata(COL.C_NO) = i + 1
         pdata(COL.C_ORG_NAME) = .GetValue(COL.C_ORG_NAME)
         pdata(COL.C_RCP_DATE) = ThaiDate(.GetValue(COL.C_RCP_DATE))
         pdata(COL.C_RCP_NO) = .GetValue(COL.C_RCP_NO)
         pdata(COL.C_JR_BUDGET_YEAR) = .GetValue(COL.C_JR_BUDGET_YEAR)
         pdata(COL.C_DISPENSER_NAME) = .GetValue(COL.C_DISPENSER_NAME)
         pdata(COL.C_RCP_DESC) = .GetValue(COL.C_RCP_DESC)
         pdata(COL.C_REF_DOC_NO) = .GetValue(COL.C_REF_DOC_NO)
         pdata(COL.C_RCP_AMT) = Format_Money(.GetValue(COL.C_RCP_AMT))
         pdata(COL.C_RECEIVE_DATE) = ThaiDate(.GetValue(COL.C_RECEIVE_DATE))
         pdata(COL.C_JR_RCP_BG_YEAR) = .GetValue(COL.C_JR_RCP_BG_YEAR)
         pdata(COL.C_GF10_NO) = .GetValue(COL.C_GF10_NO)
         pdata(COL.C_GF15_NO) = .GetValue(COL.C_GF15_NO)
         gStatus = .GetValue(COL.C_STATUS)
         pdata(COL.C_STATUS) = gStatus
         
         If gStatus = ACTIVE_CODE Then
            pdata(COL.C_STATUS) = ""
         Else
            pdata(COL.C_STATUS) = CANCEL_NAME
         End If
   
         pdata(COL.C_CANCEL_REASON) = .GetValue(COL.C_CANCEL_REASON)
         pdata(COL.C_SEND_REMERK) = .GetValue(COL.C_SEND_REMERK)
         
         If Not (strLastOrg = "" Or StrComp(pdata(COL.C_ORG_NAME), strLastOrg) = 0) Then
            mCArray.Add clsSum.GetGroupSummationAndReset("|รวม|||||||{M}||||||||2")
         End If
         
         Call clsSum.AddValues(pdata)
         mCArray.Add pdata
         
         strLastOrg = pdata(COL.C_ORG_NAME)
      Next i
      
      mCArray.Add clsSum.GetGroupSummationAndReset("|รวม|||||||{M}||||||||2")
      mCArray.Add clsSum.GetSumTotal("|รวมทั้งสิ้น|||||||{M}||||||||3")
   
   End With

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

Private Sub cboMapping_Click()
On Error GoTo ErrHandle

   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboMapping_Click")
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

Private Sub cboType_Change()
On Error GoTo ErrHandle

   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboType_Click()
On Error GoTo ErrHandle

   Call ClearGrid
   If cboType.Text = REVENUE_TYPE_DESC_A20 Or cboType.Text = REVENUE_TYPE_DESC_A21 Then
      cboMapping.Enabled = True
   Else
      cboMapping.listindex = -1
      cboMapping.Enabled = False
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkToFile_Click()
On Error GoTo ErrHandle

   If chkToFile.value = CHECKED Then
      cmdToFile.Enabled = True
      txtTofile.Locked = False
      txtTofile.Text = gAppPathReport & SCREEN_ID & ".csv"
      cmdPrint.Enabled = True
   Else
      cmdToFile.Enabled = False
      txtTofile.Text = ""
      txtTofile.Locked = True
      cmdPrint.Enabled = False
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
   
   grdData.TabStop = False
   
   If txtYear.Visible And txtYear.Enabled Then
      txtYear.SetFocus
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

Private Sub cmdOrg_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim cls As clsOrg
   
   Set cls = New clsOrg
   
   If Not OnCmdOrgClick(mskOrg, txtOrgName, cls) Then
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   Set cls = Nothing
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
'On Error GoTo ErrHandle
'
'   Dim sCondition As String
'
'   Load frmPreview
'
'   Set clsRpt.VSPrinter = frmPreview.mSVSP
'   Set clsRpt.initGrid = mCGridEx
'   clsRpt.set_SCREEN_ID = SCREEN_ID
'   clsRpt.set_TITLE_NAME = TITLE_NAME
'   clsRpt.SET_ORIENTATION = orLandscape
'   clsRpt.ColumnFormat = "2|4|5|4|5|5|5|5|4|4|4|3|4|4"
'   clsRpt.ColumnAdjust = "0.9|0.9|0.9|0.9|0.90|0.9|0.85|0.8|0.9|0.9|0.9|0.85|0.83|0.9"
'
'   sCondition = "เงื่อนไข: ปีงบประมาณ: " & txtYear.Text
'
'   If mskOrg.Text <> gConstOrgFormat Then
'      sCondition = sCondition & ", หน่วยงานผู้บันทึก: " & mskOrg.Text & " " & txtOrgName.Text
'   End If
'
'   If cboType.listindex <> 0 Then
'      sCondition = sCondition & ", ประเภทการชำระ: " & cboType.Text
'   End If
'
'   If cboMapping.listindex <> 0 Then
'      sCondition = sCondition & ", สถานะการ Mapping: " & cboMapping.Text
'   End If
'
'   If txtRcpNo.Text <> "" Then
'      sCondition = sCondition & ", เลขที่ใบเสร็จรับเงิน: " & txtRcpNo.Text
'   End If
'
'
'
'   If mskDate(0).Text <> gConstMskDate Then
'      sCondition = sCondition & ", วันที่บันทึกใบเสร็จรับเงิน: " & mskDate(0).Text
'      If mskDate(0).Text <> mskDate(1).Text Then
'         sCondition = sCondition & " ถึง " & mskDate(1).Text
'      End If
'   End If
'
'   If cboStatus.listindex <> 2 Then
'      sCondition = sCondition & ", สถานะ: " & cboStatus.Text
'   End If
'
'   clsRpt.set_CONDITION = sCondition
'
'   If chkToFile.value Then
'      If Not ValidateFileName(Trim$(txtToFile.Text)) Then Unload frmPreview: GoTo BEFORE_EXIT
'      frmPreview.mSVSP.SaveFile = True
'      frmPreview.mSVSP.FileName = Trim$(txtToFile.Text)
'      Call frmPreview.mSVSP.OpenSaveFile
'   Else
'      frmPreview.mSVSP.SaveFile = False
'   End If
'
'   If Not clsRpt.Previews(mErrCode) Then GoTo BEFORE_EXIT
'
'   Call Openform_Child(frmPreview, frmMain.hwnd, True)
'
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "cmdPrint_Click")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim FileName As String
   
   If chkToFile.value Then
      FileName = Trim$(txtTofile.Text)

      If Not ExportFile.ExportFile(FileName, ColumnName, mCArray) Then GoTo BEFORE_EXIT
      MsgBox "นำลงไฟล์เรียบร้อยแล้ว", vbOKOnly, MSG_TITLE_INFORMATION

   End If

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

   If Not ValidateData Then
      GoTo BEFORE_EXIT
   End If
   
   If Not LoadData Then
      mLock.UnlockUI
      grdData.TabStop = False
      If txtYear.Visible And txtYear.Enabled Then
         txtYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   mLock.UnlockUI
   grdData.TabStop = True
   chkToFile.Enabled = True
   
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

   If Not SelectFileDialog(cmdDialog, txtTofile) Then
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

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle

   Call ClickCalendar(mskDate(Index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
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
   
   Dim cls As clsOrg

   Set cls = New clsOrg
   
   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If Not GetOrg_Acc(cls, mskOrg) Then
      GoTo BEFORE_EXIT
   End If
   
   mskOrg.Text = cls.org_fullcode
   mskOrg.tag = cls.ORG_ID
   txtOrgName.Text = cls.org_name
   
BEFORE_EXIT:
   Set cls = Nothing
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

Private Sub txtJrBgYear_Change()
On Error GoTo ErrHandle

   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtJrBgYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtJrBgYear_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtJrBgYear)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtJrBgYear_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRcpNo_Change()
On Error GoTo ErrHandle

   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRcpNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRcpNo_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtRcpNo)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRcpNo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_Change()
On Error GoTo ErrHandle

   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtYear)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
