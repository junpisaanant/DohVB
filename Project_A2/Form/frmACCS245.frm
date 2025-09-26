VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form frmACCS245 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7515
   ClientLeft      =   0
   ClientTop       =   -105
   ClientWidth     =   12375
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7515
   ScaleWidth      =   12375
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6495
      Left            =   0
      TabIndex        =   32
      Top             =   0
      Width           =   11715
      Begin VB.Frame Frame 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการสืบค้น"
         Height          =   2120
         Index           =   0
         Left            =   80
         TabIndex        =   33
         Top             =   180
         Width           =   11550
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   2
            Left            =   2730
            Style           =   1  'Graphical
            TabIndex        =   18
            TabStop         =   0   'False
            Top             =   1340
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   3
            Left            =   4680
            Style           =   1  'Graphical
            TabIndex        =   21
            TabStop         =   0   'False
            Top             =   1340
            Width           =   375
         End
         Begin VB.ComboBox cboStatus 
            Height          =   315
            Left            =   1605
            Style           =   2  'Dropdown List
            TabIndex        =   15
            Top             =   1700
            Width           =   3450
         End
         Begin EMS.SmartTextBox txtYear 
            Height          =   315
            Left            =   1605
            TabIndex        =   2
            Top             =   240
            Width           =   585
            _ExtentX        =   1032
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
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   320
            Left            =   2280
            TabIndex        =   5
            Top             =   630
            Width           =   375
         End
         Begin VB.ComboBox cboType 
            Height          =   315
            Left            =   4935
            Style           =   2  'Dropdown List
            TabIndex        =   23
            Top             =   240
            Width           =   5040
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   345
            Left            =   10180
            TabIndex        =   24
            Top             =   270
            Width           =   1240
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   345
            Left            =   10180
            TabIndex        =   25
            Top             =   660
            Width           =   1240
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   1
            Left            =   4680
            Style           =   1  'Graphical
            TabIndex        =   13
            TabStop         =   0   'False
            Top             =   990
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   0
            Left            =   2730
            Style           =   1  'Graphical
            TabIndex        =   34
            TabStop         =   0   'False
            Top             =   990
            Width           =   375
         End
         Begin EMS.SmartTextBox txtDocNo 
            Height          =   315
            Left            =   7725
            TabIndex        =   8
            Top             =   630
            Width           =   2250
            _ExtentX        =   3969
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   1
            Left            =   3570
            TabIndex        =   12
            Top             =   990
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
            Left            =   1605
            TabIndex        =   10
            Top             =   990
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
            Left            =   2680
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   630
            Width           =   3195
            _ExtentX        =   5636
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
         Begin MSMask.MaskEdBox mskOrg 
            Height          =   315
            Left            =   1605
            TabIndex        =   4
            Top             =   630
            Width           =   645
            _ExtentX        =   1138
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   3
            Left            =   3570
            TabIndex        =   20
            Top             =   1340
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
            Index           =   2
            Left            =   1605
            TabIndex        =   17
            Top             =   1340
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
         Begin EMS.SmartTextBox txtJrPayinBgYear 
            Height          =   315
            Left            =   8595
            TabIndex        =   35
            Top             =   990
            Width           =   585
            _ExtentX        =   1032
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
            InputStyle      =   1
            MaxValue        =   2575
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
         Begin EMS.SmartTextBox txtJrRoBgYear 
            Height          =   315
            Left            =   8595
            TabIndex        =   37
            Top             =   1335
            Width           =   585
            _ExtentX        =   1032
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
            InputStyle      =   1
            MaxValue        =   2575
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
         Begin EMS.SmartTextBox txtJrRcpBgYear 
            Height          =   315
            Left            =   8595
            TabIndex        =   39
            Top             =   1695
            Width           =   585
            _ExtentX        =   1032
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
            InputStyle      =   1
            MaxValue        =   2575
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
         Begin VB.Label lblJrRcpBgYear 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ปีงบประมาณที่เงินเข้ากระทรวงการคลัง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5850
            TabIndex        =   40
            Top             =   1755
            Width           =   2655
         End
         Begin VB.Label lblJrRoBgYear 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ปีงบประมาณที่ลงบัญชีตามวันที่ผ่านรายการ RO"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5295
            TabIndex        =   38
            Top             =   1395
            Width           =   3210
         End
         Begin VB.Label lblJrPayinBgYear 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ปีงบประมาณที่ลงบัญชีตามวันที่ Pay in"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5940
            TabIndex        =   36
            Top             =   1050
            Width           =   2565
         End
         Begin VB.Label lblRoDateTo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึง"
            Height          =   195
            Left            =   3330
            TabIndex        =   19
            Top             =   1393
            Width           =   180
         End
         Begin VB.Label lblRoDateFr 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่ผ่านรายการ RO"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   110
            TabIndex        =   16
            Top             =   1393
            Width           =   1440
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "สถานะ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1085
            TabIndex        =   14
            Top             =   1760
            Width           =   465
         End
         Begin VB.Label lblYear 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ปีงบประมาณที่นำส่ง"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   215
            TabIndex        =   1
            Top             =   300
            Width           =   1335
         End
         Begin VB.Label lblDivision 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "หน่วยงาน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   860
            TabIndex        =   3
            Top             =   690
            Width           =   690
         End
         Begin VB.Label lblType 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประเภทรายรับ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3855
            TabIndex        =   22
            Top             =   300
            Width           =   1020
         End
         Begin VB.Label lblDocNo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่ใบนำฝาก (Pay in)"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6045
            TabIndex        =   7
            Top             =   690
            Width           =   1605
         End
         Begin VB.Label lblStartDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่ Pay in"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   755
            TabIndex        =   9
            Top             =   1050
            Width           =   795
         End
         Begin VB.Label lblEndDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึง"
            Height          =   195
            Left            =   3330
            TabIndex        =   11
            Top             =   1050
            Width           =   180
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   4000
         Left            =   75
         TabIndex        =   26
         Top             =   2340
         Width           =   11550
         _ExtentX        =   20373
         _ExtentY        =   7064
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
         FormatStyle(1)  =   "frmACCS245.frx":0000
         FormatStyle(2)  =   "frmACCS245.frx":015C
         FormatStyle(3)  =   "frmACCS245.frx":020C
         FormatStyle(4)  =   "frmACCS245.frx":02C0
         FormatStyle(5)  =   "frmACCS245.frx":0398
         FormatStyle(6)  =   "frmACCS245.frx":0450
         FormatStyle(7)  =   "frmACCS245.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS245.frx":0550
      End
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "นำลงไฟล์"
      Height          =   375
      Left            =   0
      TabIndex        =   27
      Top             =   6600
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   28
      Top             =   6600
      Width           =   1335
   End
   Begin VB.Frame fraToFile 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   585
      Left            =   1470
      TabIndex        =   0
      Top             =   6480
      Width           =   6645
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File :"
         Height          =   285
         Left            =   120
         TabIndex        =   30
         Top             =   210
         Width           =   1095
      End
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Height          =   375
         Left            =   6120
         TabIndex        =   29
         Top             =   150
         Width           =   375
      End
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1230
         TabIndex        =   31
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
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   8160
      Top             =   6600
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
End
Attribute VB_Name = "frmACCS245"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmACCS245"
Private Const SCREEN_ID = "ACCS245"
Private Const TITLE_NAME = "สืบค้นข้อมูลการนำส่งเงิน"

Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private mCArray_Rev As CgrdArray
Private mLock As ClsLockUI
Private clsRpt As clsPrintGrid

Private mErrCode As Long
Private ColumnName() As String

Private Enum COL
   C_NO
   C_ORG_CODE
   C_ORG_NAME
   C_PAY_IN_DATE
   C_JR_PAYIN_BG_YEAR
   C_RO_DATE
   C_JR_RO_BG_YEAR
   C_PAY_IN_NO
   C_REF_DOC_NO
   C_REVENUE_TYPE_NAME
   C_SEND_TREASURY_AMT
   C_GF10_NO
   C_GF13_NO
   C_GF16_NO
   C_GF15_NO
   C_GF15_CENTER_NO
   C_JR_RCP_BG_YEAR
   C_STATUS
   C_TOTAL_FLAG
'   C_SEND_TREASURY_ID
'   C_REVENUE_TYPE_CODE
'   C_SENDER_NAME
   C_COUNT
End Enum

Private Enum COL_REVENUE_TYPE
   C_REVENUE_TYPE_ID
   C_REVENUE_TYPE_NAME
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
   
   mskDate(2).Mask = gConstMskDateFormat
   mskDate(2).Enabled = True
   mskDate(2).TabStop = True
   cmdDate(2).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(2).TabStop = True
   
   mskDate(3).Mask = gConstMskDateFormat
   mskDate(3).Enabled = True
   mskDate(3).TabStop = True
   cmdDate(3).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(3).TabStop = True
   
   cmdSearch.TabStop = True
   cmdClear.TabStop = True
   grdData.TabStop = False
   chkToFile.TabStop = True
   txtToFile.TabStop = True
   cmdToFile.TabStop = True
   cmdExit.TabStop = True

   txtDocNo.Enabled = True
   txtDocNo.TabStop = True
   txtDocNo.alignment = vbLeftJustify
   txtDocNo.InputStyle = eNormal
   txtDocNo.MaxLength = 20
   txtDocNo.MaxValue = 0
   
   cboType.Enabled = True
   cboType.TabStop = True
   
   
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
   cboType.TabIndex = Index
   Index = Index + 1
   mskOrg.TabIndex = Index
   Index = Index + 1
   cmdOrg.TabIndex = Index
   Index = Index + 1
   txtOrgName.TabIndex = Index
   Index = Index + 1
   txtDocNo.TabIndex = Index
   Index = Index + 1
   mskDate(0).TabIndex = Index
   Index = Index + 1
   cmdDate(0).TabIndex = Index
   Index = Index + 1
   mskDate(1).TabIndex = Index
   Index = Index + 1
   cmdDate(1).TabIndex = Index
   Index = Index + 1
   txtJrPayinBgYear.TabIndex = Index
   Index = Index + 1
   mskDate(2).TabIndex = Index
   Index = Index + 1
   cmdDate(2).TabIndex = Index
   Index = Index + 1
   mskDate(3).TabIndex = Index
   Index = Index + 1
   cmdDate(3).TabIndex = Index
   Index = Index + 1
   txtJrRoBgYear.TabIndex = Index
   Index = Index + 1
   cboStatus.TabIndex = Index
   Index = Index + 1
   txtJrRcpBgYear.TabIndex = Index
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
   txtToFile.TabIndex = Index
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
      
   mskDate(0).Text = gConstMskDate
   mskDate(1).Text = gConstMskDate
   
   txtYear.Text = gUser.Default_Budget_Year
   mskOrg.Text = Format_Org(gUser.org_fullcode)
   mskOrg.tag = gUser.ORG_ID
   txtOrgName.Text = gUser.org_name
   
   Call GetCboRevenueType
   
'1 = ยกเลิก
'2 = ตรวจรับเงินแล้ว
'3 = รอการตรวจรับ
'4 = ทั้งหมด


   cboStatus.Clear
   cboStatus.AddItem "ทั้งหมด"
   cboStatus.AddItem "ยกเลิก"
   cboStatus.AddItem "ตรวจรับเงินแล้ว"
   cboStatus.AddItem "รอการตรวจรับเงิน"
   cboStatus.AddItem "รอส่งส่วนกลาง"
   cboStatus.AddItem "ส่วนกลางส่งกลับแก้ไข"
   cboStatus.AddItem "สถานะใช้งานทั้งหมด (ไม่รวมยกเลิก)"
   cboStatus.listindex = 0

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
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสหน่วยงาน", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อหน่วยงาน", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่นำฝาก (Pay in)", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบฯ ที่ลงบัญชีตามวันที่ Pay in", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ RO", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบฯ ที่ลงบัญชีตามวันที่ RO", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบนำฝาก (Pay in)", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เอกสารอ้างอิง", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทรายรับที่นำส่ง", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่นำส่ง", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ GF10", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ GF13", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ GF16", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ GF15 (ภูมิภาค)", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ GF15 (ส่วนกลาง)", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบฯ ที่เงินเข้ากระทรวงการคลัง", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "TOTAL_FLAG", 3, jgexAlignLeft, , , False)
  
   m_TotalWidth = 20
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   Call mCArray.Init(COL.C_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   ReDim ColumnName(COL.C_COUNT) As String
   ColumnName(COL.C_NO) = "ลำดับที่"
   ColumnName(COL.C_ORG_CODE) = "รหัสหน่วยงาน"
   ColumnName(COL.C_ORG_NAME) = "ชื่อหน่วยงาน"
   ColumnName(COL.C_PAY_IN_DATE) = "วันที่นำฝาก (Pay in)"
   ColumnName(COL.C_JR_PAYIN_BG_YEAR) = "ปีงบฯ ที่ลงบัญชีตามวันที่ Pay in"
   ColumnName(COL.C_RO_DATE) = "วันที่ RO"
   ColumnName(COL.C_JR_RO_BG_YEAR) = "ปีงบฯ ที่ลงบัญชีตามวันที่ RO"
   ColumnName(COL.C_PAY_IN_NO) = "เลขที่ใบนำฝาก (Pay in)"
   ColumnName(COL.C_REF_DOC_NO) = "เลขที่เอกสารอ้างอิง"
   ColumnName(COL.C_REVENUE_TYPE_NAME) = "ประเภทรายรับที่นำส่ง"
   ColumnName(COL.C_SEND_TREASURY_AMT) = "จำนวนเงินที่นำส่ง"
   ColumnName(COL.C_GF10_NO) = "เลขที่ GF10"
   ColumnName(COL.C_GF13_NO) = "เลขที่ GF13"
   ColumnName(COL.C_GF16_NO) = "เลขที่ GF16"
   ColumnName(COL.C_GF15_NO) = "เลขที่ GF15 (ภูมิภาค)"
   ColumnName(COL.C_GF15_CENTER_NO) = "เลขที่ GF15 (ส่วนกลาง)"
   ColumnName(COL.C_JR_RCP_BG_YEAR) = "ปีงบฯ ที่เงินเข้ากระทรวงการคลัง"
   ColumnName(COL.C_STATUS) = "สถานะ"
   
   'O = org total
   'A = all total
   Dim fmtCon As JSFmtConditions
   Set fmtCon = grdData.FmtConditions
   With fmtCon
      With .Add(COL.C_TOTAL_FLAG + 1, jgexEqual, "O").FormatStyle
         .BackColor = &HC0FFFF
         .FontBold = True
         .TextAlignment = jgexAlignRight
      End With
      With .Add(COL.C_TOTAL_FLAG + 1, jgexEqual, "A").FormatStyle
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

Private Function GetCboRevenueType() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim pData(COL_REVENUE_TYPE.C_COUNT) As String
   Dim i As Long
   Dim cls As clsPipeData
   
   Dim sSRH_OPTION As String
   Dim sORG_ID As String
   Dim sBUDGET_YEAR As String
   Dim sSEND_FLAG As String
   
   GetCboRevenueType = False
   
   Set mCArray_Rev = New CgrdArray
   Call mCArray_Rev.Init(COL_REVENUE_TYPE.C_COUNT)
   
   sSRH_OPTION = "3"
   sORG_ID = gUser.ORG_ID
   sBUDGET_YEAR = txtYear.Text
   sSEND_FLAG = "Y"

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "SRH_OPTION", sSRH_OPTION) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SEND_FLAG", sSEND_FLAG) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", sORG_ID) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, "A2_LstRevenueTypeForRcp", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT

   RowCount = val(SASDGetValue(gSaSc, rcode, row_count))
   
   Set cls = New clsPipeData
   
   If Not cls.Init(gSaSc, ColumnPipe, RowCount, COL_REVENUE_TYPE.C_COUNT, rcode) Then
      GoTo BEFORE_EXIT
   End If
      
   Call cls.SetValue(COL_REVENUE_TYPE.C_REVENUE_TYPE_ID, "REVENUE_TYPE_ID")
   Call cls.SetValue(COL_REVENUE_TYPE.C_REVENUE_TYPE_NAME, "REVENUE_TYPE_NAME")
   
   cboType.Clear
   cboType.AddItem ""
   
   For i = 1 To RowCount
      pData(COL_REVENUE_TYPE.C_REVENUE_TYPE_ID) = cls.GetValue(COL_REVENUE_TYPE.C_REVENUE_TYPE_ID)
      pData(COL_REVENUE_TYPE.C_REVENUE_TYPE_NAME) = cls.GetValue(COL_REVENUE_TYPE.C_REVENUE_TYPE_NAME)
      
      cboType.AddItem pData(COL_REVENUE_TYPE.C_REVENUE_TYPE_NAME)
      mCArray_Rev.Add pData
   Next i

   GetCboRevenueType = True

BEFORE_EXIT:
   Set cls = Nothing
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetCboRevenueType")
   err.Raise gErrhandler.LastErrNo, "GetCboRevenueType", gErrhandler.LastErrMsg
End Function

Private Sub ClearCondition()
On Error GoTo ErrHandle
   
   txtYear.Text = gUser.Default_Budget_Year
   mskOrg.Text = Format_Org(gUser.org_fullcode)
   mskOrg.tag = gUser.ORG_ID
   txtOrgName.Text = gUser.org_name
   mskDate(0).Text = gConstMskDate
   mskDate(1).Text = gConstMskDate
   mskDate(2).Text = gConstMskDate
   mskDate(3).Text = gConstMskDate
   txtJrPayinBgYear.Text = ""
   txtJrRoBgYear.Text = ""
   txtJrRcpBgYear.Text = ""
   txtDocNo.Text = ""
   cboType.listindex = -1
   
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
   chkToFile.value = Unchecked
   txtToFile.Text = ""
   chkToFile.Enabled = False
   cmdToFile.Enabled = False
   txtToFile.Locked = True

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
   
   If Not AccValidate_Org_Ex(mskOrg, txtOrgName, "หน่วยงาน", False) Then
      mLock.UnlockUI
      If mskOrg.Visible And mskOrg.Enabled Then
         mskOrg.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtDocNo.Text, lblDocNo.Caption, 1, 20, False, False) Then
      mLock.UnlockUI
      If txtDocNo.Visible And txtDocNo.Enabled Then
         txtDocNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If mskOrg.tag <> "" And cboType.ListCount < 1 Then
      Call GetCboRevenueType
   End If
   
   If Not AccValidate_Date_FromTo_Ex(mskDate(0), mskDate(1), "วันที่ Pay in จาก", "วันที่ Pay in ถึง", False, False, , eERR) Then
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
      
      If Not AccValidate_Date_FromTo_Ex(mskDate(2), mskDate(3), "วันที่ผ่านรายการ RO จาก", "วันที่ผ่านรายการ RO ถึง", False, False, , eERR) Then
      mLock.UnlockUI
      If eERR = ERR_TYPE_FROM Then
         If mskDate(2).Visible And mskDate(2).Enabled Then
            mskDate(2).SetFocus
         End If
      Else
         If mskDate(3).Visible And mskDate(3).Enabled Then
            mskDate(3).SetFocus
         End If
      End If
      GoTo BEFORE_EXIT
   End If
   
'   ปีงบประมาณที่ลงบัญชีตามวันที่ Pay in
   If Not AccValidate_Lengh(txtJrPayinBgYear.Text, lblJrPayinBgYear.Caption, 4, 4, False) Then
      mLock.UnlockUI
      If txtJrPayinBgYear.Visible And txtJrPayinBgYear.Enabled Then
         txtJrPayinBgYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   'ปีงบประมาณที่ลงบัญชีตามวันที่ผ่านรายการ RO
   If Not AccValidate_Lengh(txtJrRoBgYear.Text, lblJrRoBgYear.Caption, 4, 4, False) Then
      mLock.UnlockUI
      If txtJrRoBgYear.Visible And txtJrRoBgYear.Enabled Then
         txtJrRoBgYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
'   ปีงบประมาณที่เงินเข้ากระทรวงการคลัง
   If Not AccValidate_Lengh(txtJrRcpBgYear.Text, lblJrRcpBgYear.Caption, 4, 4, False) Then
      mLock.UnlockUI
      If txtJrRcpBgYear.Visible And txtJrRcpBgYear.Enabled Then
         txtJrRcpBgYear.SetFocus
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
   Dim pData() As String
   Dim i As Long
   Dim cls As clsPipeData
   Dim cls2 As clsPipeData
   
   Dim sBUDGET_YEAR As String
   Dim sORG_ID As String
   Dim sPAY_IN_NO As String
   Dim sPAY_IN_DATE_FROM As String
   Dim sPAY_IN_DATE_TO As String
   Dim sRO_DATE_FR As String
   Dim sRO_DATE_TO As String
   Dim sREVENUE_TYPE_ID As String
   Dim sSTATUS As String
   Dim gSendTreasuryAmt As String
   
   Dim clsSum As New clsSummation
   Dim oldOrgCode As String
   Dim curOrgCode As String

   LoadData = False
   
   sBUDGET_YEAR = txtYear.Text
   sORG_ID = mskOrg.tag
   sPAY_IN_NO = txtDocNo.Text
   sPAY_IN_DATE_FROM = DateDMY2YMD(mskDate(0).Text)
   sPAY_IN_DATE_TO = DateDMY2YMD(mskDate(1).Text)
   sRO_DATE_FR = DateDMY2YMD(mskDate(2).Text)
   sRO_DATE_TO = DateDMY2YMD(mskDate(3).Text)
   sREVENUE_TYPE_ID = mCArray_Rev(cboType.listindex, COL_REVENUE_TYPE.C_REVENUE_TYPE_ID)
   
   Select Case cboStatus.listindex
      Case 0: sSTATUS = "4"
      Case 1: sSTATUS = "1"
      Case 2: sSTATUS = "2"
      Case 3: sSTATUS = "3"
      Case 4: sSTATUS = "5"
      Case 5: sSTATUS = "6"
      Case 6: sSTATUS = "7"
   End Select
   
   
   mCArray.Clear
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBUDGET_YEAR) Then GoTo BEFORE_EXIT
   
   If sORG_ID <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", sORG_ID) Then GoTo BEFORE_EXIT
   End If
   
   If sPAY_IN_NO <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "PAY_IN_NO", sPAY_IN_NO) Then GoTo BEFORE_EXIT
   End If
   
   If sPAY_IN_DATE_FROM <> gConstMskDate Then
      If Not SASDAddVar(gSaSc, pSASD, "PAY_IN_DATE_FR", sPAY_IN_DATE_FROM) Then GoTo BEFORE_EXIT
   End If
   
   If sPAY_IN_DATE_TO <> gConstMskDate Then
      If Not SASDAddVar(gSaSc, pSASD, "PAY_IN_DATE_TO", sPAY_IN_DATE_TO) Then GoTo BEFORE_EXIT
   End If
   
   If sRO_DATE_FR <> gConstMskDate Then
      If Not SASDAddVar(gSaSc, pSASD, "RO_DATE_FR", sRO_DATE_FR) Then GoTo BEFORE_EXIT
   End If
   
   If sRO_DATE_TO <> gConstMskDate Then
      If Not SASDAddVar(gSaSc, pSASD, "RO_DATE_TO", sRO_DATE_TO) Then GoTo BEFORE_EXIT
   End If
   
   If sREVENUE_TYPE_ID <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "REVENUE_TYPE_ID", sREVENUE_TYPE_ID) Then GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSaSc, pSASD, "STATUS", sSTATUS) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "JR_PAYIN_BG_YEAR", Trim$(txtJrPayinBgYear.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "JR_RO_BG_YEAR", Trim$(txtJrRoBgYear.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "JR_RCP_BG_YEAR", Trim$(txtJrRcpBgYear.Text)) Then GoTo BEFORE_EXIT
      
   If Not modUtil.CallService(gSaSc, "A2_SrhSendTreasury", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   RowCount = val(SASDGetValue(gSaSc, rcode, row_count))

   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, RowPipe, RowCount, COL.C_COUNT, rcode) Then
      GoTo BEFORE_EXIT
   End If

   Call clsSum.Init(COL.C_COUNT)

   Dim pSumData() As String
   Dim dSumOrgSEND_TREASURY_AMT As Double
   Dim dSumSEND_TREASURY_AMT As Double
   
   For i = 0 To RowCount - 1
      Call cls.SetValue(i, "RECORD")
      ReDim pData(COL.C_COUNT) As String
      
      pData(COL.C_NO) = i + 1
'      pData(COL.C_SEND_TREASURY_ID) = cls.GetValue(i)
'      pData(COL.C_REVENUE_TYPE_CODE) = cls.GetValue(i)
      curOrgCode = cls.GetValue(i)

      If Not oldOrgCode = curOrgCode Then
         If Not oldOrgCode = "" Then
            ReDim pSumData(COL.C_COUNT) As String
            pSumData(COL.C_REVENUE_TYPE_NAME) = "รวม"
            pSumData(COL.C_SEND_TREASURY_AMT) = Format_Money(CStr(dSumOrgSEND_TREASURY_AMT))
            pSumData(COL.C_TOTAL_FLAG) = "O"
            
            mCArray.Add pSumData
            
            dSumSEND_TREASURY_AMT = dSumSEND_TREASURY_AMT + dSumOrgSEND_TREASURY_AMT
            dSumOrgSEND_TREASURY_AMT = 0
         End If
      End If

      pData(COL.C_ORG_CODE) = curOrgCode
      pData(COL.C_ORG_NAME) = cls.GetValue(i)
      pData(COL.C_PAY_IN_DATE) = ThaiDate(cls.GetValue(i))
      pData(COL.C_JR_PAYIN_BG_YEAR) = cls.GetValue(i)
      pData(COL.C_RO_DATE) = ThaiDate(cls.GetValue(i))
      pData(COL.C_JR_RO_BG_YEAR) = cls.GetValue(i)
      pData(COL.C_PAY_IN_NO) = cls.GetValue(i)
      pData(COL.C_REVENUE_TYPE_NAME) = cls.GetValue(i)
      gSendTreasuryAmt = cls.GetValue(i)
      pData(COL.C_SEND_TREASURY_AMT) = Format_Money(gSendTreasuryAmt)
      pData(COL.C_GF10_NO) = cls.GetValue(i)
      pData(COL.C_GF13_NO) = cls.GetValue(i)
      pData(COL.C_GF16_NO) = cls.GetValue(i)
      pData(COL.C_GF15_NO) = cls.GetValue(i)
      pData(COL.C_GF15_CENTER_NO) = cls.GetValue(i)
'      pData(COL.C_SENDER_NAME) = cls.GetValue(i)
      pData(COL.C_JR_RCP_BG_YEAR) = cls.GetValue(i)
      pData(COL.C_STATUS) = cls.GetValue(i)
      pData(COL.C_REF_DOC_NO) = gSaSc.SASDGetValue(rcode, "REF_DOC_NO[" & i & "]")
      
      dSumOrgSEND_TREASURY_AMT = dSumOrgSEND_TREASURY_AMT + CDbl(gSendTreasuryAmt)
      oldOrgCode = curOrgCode
      
      mCArray.Add pData
   Next i
   
   '==== รายการสุดท้าย
   ReDim pSumData(COL.C_COUNT) As String
   pSumData(COL.C_REVENUE_TYPE_NAME) = "รวม"
   pSumData(COL.C_SEND_TREASURY_AMT) = Format_Money(CStr(dSumOrgSEND_TREASURY_AMT))
   pSumData(COL.C_TOTAL_FLAG) = "O"
   
   mCArray.Add pSumData
   
   dSumSEND_TREASURY_AMT = dSumSEND_TREASURY_AMT + dSumOrgSEND_TREASURY_AMT
   dSumOrgSEND_TREASURY_AMT = 0
   
   '==== รายการรวมทั้งสิ้น
   ReDim pSumData(COL.C_COUNT) As String
   pSumData(COL.C_REVENUE_TYPE_NAME) = "รวมทั้งสิ้น"
   pSumData(COL.C_SEND_TREASURY_AMT) = Format_Money(CStr(dSumSEND_TREASURY_AMT))
   pSumData(COL.C_TOTAL_FLAG) = "A"
   
   mCArray.Add pSumData
   
   LoadData = True

BEFORE_EXIT:
   mCGridEx.Rebind
   Set cls = Nothing
   Set clsSum = Nothing
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Set cls = Nothing
   Set clsSum = Nothing
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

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

Private Sub cboType_Click()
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

Private Sub chkToFile_Click()
On Error GoTo ErrHandle

   If chkToFile.value = CHECKED Then
      cmdToFile.Enabled = True
      txtToFile.Locked = False
      txtToFile.Text = gAppPathReport & SCREEN_ID & ".csv"
      cmdPrint.Enabled = True
   Else
      cmdToFile.Enabled = False
      txtToFile.Text = ""
      txtToFile.Locked = True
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
   
   If txtYear.Visible And txtYear.Enabled Then
      txtYear.SetFocus
   End If
   
   grdData.TabStop = False
   cboStatus.listindex = 0
   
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
'   clsRpt.ColumnFormat = "2|3|4|4|5|5|5|5|4|4|4|4|4|3"
'   clsRpt.ColumnAdjust = "0|0|0|0|0.90|0|0.85|0|0|0|0|0.85|0.83|0.9"
'
'   sCondition = "เงื่อนไข: ปีงบประมาณ " & txtYear.Text
'
'   If mskOrg.Text <> gConstOrgFormat Then
'      sCondition = sCondition & ", หน่วยงาน " & mskOrg.Text & " " & txtOrgName.Text
'   End If
'
'   If txtDocNo.Text <> "" Then
'      sCondition = sCondition & ", เลขที่ใบนำฝาก (Pay in) " & txtDocNo.Text
'   End If
'
'   If mskDate(0).Text <> gConstMskDate Then
'      sCondition = sCondition & ", วันที่นำส่งเงิน " & mskDate(0).Text
'      If mskDate(0).Text <> mskDate(1).Text Then
'         sCondition = sCondition & " ถึง " & mskDate(1).Text
'      End If
'   End If
'
'   If mskDate(2).Text <> gConstMskDate Then
'      sCondition = sCondition & ", วันที่ RO " & mskDate(2).Text
'      If mskDate(2).Text <> mskDate(3).Text Then
'         sCondition = sCondition & " ถึง " & mskDate(3).Text
'      End If
'   End If
'
'   If cboStatus.listindex <> 0 Then
'      sCondition = sCondition & ", สถานะ " & cboStatus.Text
'   End If
'
'   If cboType.Text <> "" Then
'      sCondition = sCondition & ", ประเภทรายรับที่นำส่ง " & cboType.Text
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
      FileName = Trim$(txtToFile.Text)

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

Private Sub txtDocNo_Change()
On Error GoTo ErrHandle

   Call ClearGrid
   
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

Private Sub txtJrPayinBgYear_Change()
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
   Call gErrhandler.LogError(MODULE_NAME, "txtJrPayinBgYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtJrPayinBgYear_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtJrPayinBgYear)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtJrPayinBgYear_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtJrRcpBgYear_Change()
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
   Call gErrhandler.LogError(MODULE_NAME, "txtJrRcpBgYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtJrRcpBgYear_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtJrRcpBgYear)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtJrRcpBgYear_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtJrRoBgYear_Change()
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
   Call gErrhandler.LogError(MODULE_NAME, "txtJrRoBgYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtJrRoBgYear_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtJrRoBgYear)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtJrRoBgYear_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClearGrid
   cboType.Clear
   
   If Len(txtYear.Text) <> 4 Then
      GoTo BEFORE_EXIT
   End If
   
   If Not GetCboRevenueType Then
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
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
