VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmACCS242 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7575
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11805
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7575
   ScaleWidth      =   11805
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6495
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   11715
      Begin VB.CommandButton cmdDetail 
         Caption         =   "รายละเอียดการแจ้งหนี้และการชำระ"
         Height          =   375
         Left            =   8430
         TabIndex        =   9
         Top             =   6015
         Width           =   3165
      End
      Begin VB.Frame Frame 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการสืบค้น"
         Height          =   2205
         Index           =   0
         Left            =   90
         TabIndex        =   3
         Top             =   120
         Width           =   11535
         Begin EMS.SmartTextBox txtRenterName 
            Height          =   315
            Index           =   1
            Left            =   7800
            TabIndex        =   41
            TabStop         =   0   'False
            Top             =   1410
            Width           =   3400
            _ExtentX        =   6006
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
         Begin VB.CommandButton cmdRenter 
            Caption         =   "..."
            Height          =   320
            Index           =   1
            Left            =   7395
            TabIndex        =   40
            Top             =   1410
            Width           =   375
         End
         Begin EMS.SmartTextBox txtRenterCode 
            Height          =   315
            Index           =   1
            Left            =   6720
            TabIndex        =   39
            Top             =   1410
            Width           =   645
            _ExtentX        =   1138
            _ExtentY        =   556
            Alignment       =   2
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
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Index           =   1
            Left            =   7800
            TabIndex        =   36
            TabStop         =   0   'False
            Top             =   1770
            Width           =   3405
            _ExtentX        =   6006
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
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Index           =   0
            Left            =   2610
            TabIndex        =   35
            TabStop         =   0   'False
            Top             =   1770
            Width           =   3405
            _ExtentX        =   6006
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
         Begin EMS.SmartTextBox txtRentYear 
            Height          =   315
            Index           =   1
            Left            =   7050
            TabIndex        =   34
            Top             =   690
            Width           =   615
            _ExtentX        =   1085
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
         Begin EMS.SmartTextBox txtRentYear 
            Height          =   315
            Index           =   0
            Left            =   3270
            TabIndex        =   33
            Top             =   690
            Width           =   615
            _ExtentX        =   1085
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
            BackColor       =   &H00FFFFFF&
            Height          =   315
            Index           =   1
            Left            =   5280
            Style           =   2  'Dropdown List
            TabIndex        =   28
            Top             =   690
            Width           =   1485
         End
         Begin VB.ComboBox cboMonth 
            BackColor       =   &H00FFFFFF&
            Height          =   315
            Index           =   0
            Left            =   1560
            Style           =   2  'Dropdown List
            TabIndex        =   27
            Top             =   690
            Width           =   1485
         End
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   320
            Index           =   1
            Left            =   7395
            TabIndex        =   22
            Top             =   1770
            Width           =   375
         End
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   320
            Index           =   0
            Left            =   2220
            TabIndex        =   21
            Top             =   1770
            Width           =   375
         End
         Begin VB.ComboBox cboStatus 
            Height          =   315
            Left            =   5280
            Style           =   2  'Dropdown List
            TabIndex        =   19
            Top             =   1050
            Width           =   2415
         End
         Begin EMS.SmartTextBox txtRenterName 
            Height          =   315
            Index           =   0
            Left            =   2610
            TabIndex        =   11
            TabStop         =   0   'False
            Top             =   1410
            Width           =   3405
            _ExtentX        =   6006
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
            Index           =   0
            Left            =   1560
            TabIndex        =   12
            Top             =   1410
            Width           =   645
            _ExtentX        =   1138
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
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   10080
            TabIndex        =   7
            Top             =   630
            Width           =   1335
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   10080
            TabIndex        =   6
            Top             =   210
            Width           =   1335
         End
         Begin VB.CommandButton cmdRenter 
            Caption         =   "..."
            Height          =   320
            Index           =   0
            Left            =   2220
            TabIndex        =   5
            Top             =   1410
            Width           =   375
         End
         Begin VB.ComboBox cboRenterType 
            Height          =   315
            Left            =   1560
            Style           =   2  'Dropdown List
            TabIndex        =   4
            Top             =   1050
            Width           =   2355
         End
         Begin EMS.SmartTextBox txtYear 
            Height          =   315
            Left            =   2430
            TabIndex        =   16
            Top             =   330
            Width           =   615
            _ExtentX        =   1085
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
         Begin MSMask.MaskEdBox mskOrg 
            Height          =   315
            Index           =   0
            Left            =   1560
            TabIndex        =   23
            Top             =   1770
            Width           =   645
            _ExtentX        =   1138
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskOrg 
            Height          =   315
            Index           =   1
            Left            =   6720
            TabIndex        =   24
            Top             =   1770
            Width           =   645
            _ExtentX        =   1138
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            Height          =   195
            Left            =   6300
            TabIndex        =   38
            Top             =   1500
            Width           =   315
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ประเภทผู้เช่า"
            Height          =   195
            Left            =   225
            TabIndex        =   37
            Top             =   1110
            Width           =   1245
         End
         Begin VB.Label Label8 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ถึงเดือน"
            Height          =   195
            Left            =   4620
            TabIndex        =   32
            Top             =   750
            Width           =   585
         End
         Begin VB.Label Label9 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ปี"
            Height          =   195
            Left            =   6780
            TabIndex        =   31
            Top             =   750
            Width           =   165
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ค่าเช่าประจำเดือน"
            Height          =   195
            Left            =   195
            TabIndex        =   30
            Top             =   750
            Width           =   1275
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ปี"
            Height          =   195
            Left            =   3090
            TabIndex        =   29
            Top             =   750
            Width           =   105
         End
         Begin VB.Label lblRentOrg 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6435
            TabIndex        =   26
            Top             =   1830
            Width           =   180
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ศูนย์ ผู้ให้เช่า"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   525
            TabIndex        =   25
            Top             =   1830
            Width           =   945
         End
         Begin VB.Label lblUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ผู้เช่า"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1110
            TabIndex        =   20
            Top             =   1470
            Width           =   360
         End
         Begin VB.Label lblYear 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ค่าเช่าประจำปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   600
            TabIndex        =   18
            Top             =   390
            Width           =   1740
         End
         Begin VB.Label lblStatus 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "สถานะ"
            Height          =   195
            Left            =   4740
            TabIndex        =   8
            Top             =   1110
            Width           =   465
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   3615
         Left            =   60
         TabIndex        =   10
         Top             =   2370
         Width           =   11565
         _ExtentX        =   20399
         _ExtentY        =   6376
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
         FormatStyle(1)  =   "frmACCS242.frx":0000
         FormatStyle(2)  =   "frmACCS242.frx":00E0
         FormatStyle(3)  =   "frmACCS242.frx":023C
         FormatStyle(4)  =   "frmACCS242.frx":02EC
         FormatStyle(5)  =   "frmACCS242.frx":03A0
         FormatStyle(6)  =   "frmACCS242.frx":0478
         FormatStyle(7)  =   "frmACCS242.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS242.frx":0550
      End
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   90
      TabIndex        =   0
      Top             =   6600
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10335
      TabIndex        =   1
      Top             =   6600
      Width           =   1335
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   8460
      Top             =   6570
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
   Begin VB.Frame fraToFile 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   585
      Left            =   1620
      TabIndex        =   13
      Top             =   6450
      Width           =   6645
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1200
         TabIndex        =   17
         Top             =   180
         Width           =   4845
         _ExtentX        =   8546
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Height          =   345
         Left            =   6120
         TabIndex        =   15
         Top             =   150
         Width           =   375
      End
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File :"
         Height          =   285
         Left            =   120
         TabIndex        =   14
         Top             =   210
         Width           =   1095
      End
   End
End
Attribute VB_Name = "frmACCS242"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmACCS242"
Private Const SCREEN_ID = "ACCS242"
Private Const TITLE_NAME = "สืบค้นข้อมูลทะเบียนลูกหนี้ค่าเช่า"

Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private mLock As ClsLockUI
Private mErrCode As Long
Private clsRpt As clsPrintGrid

Private Enum COL
   C_RENT_ORG_NAME
   C_RENTER_NAME
   C_RECEIPT_ADDR1
   C_DEBIT_AMT
   C_CREDIT_AMT
   C_RECOUP_AMT
   C_CLOSE_INV_AMT
   C_REMAIN_AMT
   C_WITHDRAW_AMT
   C_STATUS
   C_RENTER_ID
   C_RENT_ORG_ID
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
         
   cboStatus.Enabled = True
   cboStatus.TabStop = True
   
   cboRenterType.Enabled = True
   cboRenterType.TabStop = True
   
   txtRenterCode(0).Enabled = True
   txtRenterCode(0).TabStop = True
   txtRenterCode(0).alignment = vbCenter
   txtRenterCode(0).InputStyle = eNormal
   txtRenterCode(0).MaxLength = 5
   txtRenterCode(0).MaxValue = 0
   cmdRenter(0).TabStop = True

   txtRenterCode(1).Enabled = True
   txtRenterCode(1).TabStop = True
   txtRenterCode(1).alignment = vbCenter
   txtRenterCode(1).InputStyle = eNormal
   txtRenterCode(1).MaxLength = 5
   txtRenterCode(1).MaxValue = 0
   cmdRenter(1).TabStop = True

   
   cmdSearch.TabStop = True
   cmdClear.TabStop = True
   grdData.TabStop = False
   cmdPrint.TabStop = True
   chkToFile.TabStop = True
   txtToFile.TabStop = False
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
   cboMonth(0).TabIndex = Index
   Index = Index + 1
   txtRentYear(0).TabIndex = Index
   Index = Index + 1
   cboMonth(1).TabIndex = Index
   Index = Index + 1
   txtRentYear(1).TabIndex = Index
   Index = Index + 1
   cboRenterType.TabIndex = Index
   Index = Index + 1
   cboStatus.TabIndex = Index
   Index = Index + 1
   txtRenterCode(0).TabIndex = Index
   Index = Index + 1
   cmdRenter(0).TabIndex = Index
   Index = Index + 1
   txtRenterCode(1).TabIndex = Index
   Index = Index + 1
   cmdRenter(1).TabIndex = Index
   Index = Index + 1
   mskOrg(0).TabIndex = Index
   Index = Index + 1
   cmdOrg(0).TabIndex = Index
   Index = Index + 1
   mskOrg(1).TabIndex = Index
   Index = Index + 1
   cmdOrg(1).TabIndex = Index
   Index = Index + 1
   cmdSearch.TabIndex = Index
   Index = Index + 1
   cmdClear.TabIndex = Index
   Index = Index + 1
   grdData.TabIndex = Index
   Index = Index + 1
   cmdDetail.TabIndex = Index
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
   err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub InitData()
On Error GoTo ErrHandle

   Dim i As Integer
   
   Call InitForm_Style(Me, True, True, True)
        
   For i = 0 To cboMonth.count - 1
         cboMonth(i).Clear
         Call LoadComboMonth(cboMonth(i))
         Call cboMonth(i).AddItem("", 0)
   Next i
   
   cboStatus.Clear
   cboStatus.AddItem "ทั้งหมด"
   cboStatus.AddItem "ค้างชำระ"
   cboStatus.AddItem "ชำระครบแล้ว"
   cboStatus.AddItem "ชำระเกิน"
   cboStatus.listindex = 0
         
   cboRenterType.Clear
   cboRenterType.AddItem RENTER_TYPE_DESC_A
   cboRenterType.AddItem RENTER_TYPE_DESC_B
   cboRenterType.AddItem RENTER_TYPE_DESC_C
   cboRenterType.AddItem RENTER_TYPE_DESC_D
   cboRenterType.AddItem "ทั้งหมด"
   cboRenterType.listindex = 4
    
   txtYear.Text = gUser.Default_Budget_Year
   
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
Dim fmtCon As JSFmtConditions

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์ฯ ผู้ให้เช่า", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อลูกหนี้", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ที่อยู่", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่แจ้งหนี้ (เดบิต)", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่นำส่ง (เครดิต)", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่หักกลบลบหนี้", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ปิดใบแจ้งหนี้", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ค้างชำระ", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ลดหนี้ (รอถอนคืน)", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสลูกหนี้", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสศูนย์ฯ ผู้ให้เช่า", 0, jgexAlignLeft, , , False)
      
   m_TotalWidth = 18
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 400)
      
   Call mCArray.Init(COL.C_COUNT)
   
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   
   Set fmtCon = grdData.FmtConditions
   With fmtCon
      With .Add(COL.C_RECEIPT_ADDR1 + 1, jgexEqual, "รวม").FormatStyle
               .BackColor = &HC0FFFF
               .FontBold = True
               .TextAlignment = jgexAlignRight
      End With
      
      With .Add(COL.C_RECEIPT_ADDR1 + 1, jgexEqual, "รวมทั้งสิ้น").FormatStyle
               .BackColor = &HC0E0FF
               .FontBold = True
               .TextAlignment = jgexAlignRight
      End With
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ClearCondition()
On Error GoTo ErrHandle
  Dim i As Integer
  
   txtYear.Text = gUser.Default_Budget_Year
   cboStatus.listindex = 0
   cboMonth(0).listindex = 0
   cboMonth(1).listindex = 0
   txtRentYear(0).Text = ""
   txtRentYear(1).Text = ""
   cboRenterType.listindex = 4
   
    For i = 0 To 1
      'ศูนย์ผู้ให้เช่า
      mskOrg(i).Text = gConstOrgFormat
      txtOrgName(i).Text = ""
      'ผู้เช่า
      txtRenterCode(i).Text = ""
      txtRenterName(i).Text = ""
   Next i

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
   txtToFile.Text = ""
   chkToFile.Enabled = False
   cmdToFile.Enabled = False
   txtToFile.Locked = True
   cmdDetail.Enabled = False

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
   Dim cls As clsRenter
   Dim strMyFr As String
   Dim strMyTo As String
   Dim mm As String
   Set cls = New clsRenter

   
   If Not AccValidate_BudgetYear(txtYear.Text, lblYear.Caption, True) Then
      mLock.UnlockUI
      If txtYear.Visible And txtYear.Enabled Then
         txtYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
    '====== ค่าเช่าประจำเดือน / ปี
   mm = ""
   strMyFr = ""
   strMyTo = ""
   If cboMonth(0).Text <> "" Then
      Call GetIndexOfCboMonth(cboMonth(0), mm)
      mm = Format$(val(mm), "00")
      If txtRentYear(0).Text = "" Then
            MsgBox GetMsg(Missing_Data, "ปี (จาก)"), vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            If txtRentYear(0).Visible And txtRentYear(0).Enabled Then
               txtRentYear(0).SetFocus
            End If
            GoTo BEFORE_EXIT
      End If

      strMyFr = Trim(txtRentYear(0).Text) & mm
   End If

   If cboMonth(1).Text <> "" Then
      Call GetIndexOfCboMonth(cboMonth(1), mm)
      mm = Format$(val(mm), "00")
      If txtRentYear(1).Text = "" Then
            MsgBox GetMsg(Missing_Data, "ปี (ถึง)"), vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            If txtRentYear(1).Visible And txtRentYear(1).Enabled Then
               txtRentYear(1).SetFocus
            End If
            GoTo BEFORE_EXIT
      End If

      strMyTo = Trim(txtRentYear(1).Text) & mm
   Else
      If cboMonth(0).Text <> "" Then cboMonth(1).Text = cboMonth(0).Text
      strMyTo = strMyFr
   End If

   If val(strMyFr) > val(strMyTo) Then
         MsgBox "ข้อมูลค่าเช่าประจำเดือน (จาก) มากกว่า ถึง  โปรดระบุใหม่", vbExclamation, MSG_TITLE_EXCLAMATION
         mLock.UnlockUI
         If cboMonth(0).Visible And cboMonth(0).Enabled Then
            cboMonth(0).SetFocus
         End If
         GoTo BEFORE_EXIT
   End If
   
'==== ศูนย์ฯ ผู้ให้เช่า
  '==== ศูนย์ฯ ผู้ให้เช่า
    If mskOrg(0).Text <> gConstOrgFormat And mskOrg(1).Text = gConstOrgFormat Then mskOrg(1).Text = mskOrg(0).Text
    If txtOrgName(0).Text <> "" And txtOrgName(1).Text = "" Then txtOrgName(1).Text = txtOrgName(0).Text
       
    If Not AccValidate_Org_FromTo_Ex(mskOrg(0), txtOrgName(0), mskOrg(1), txtOrgName(1), "ศูนย์ฯ ผู้ให้เช่า", "ศูนย์ฯ ผู้ให้เช่า (ถึง)", False, False, eERR) Then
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
    
     '==== ผู้เช่า =========
   If txtRenterCode(0).Text <> "" And txtRenterCode(1).Text = "" Then
      txtRenterCode(1).Text = txtRenterCode(0).Text
      txtRenterName(1).Text = txtRenterName(0).Text
   End If
   
   If Not AccValidate_Renter_FromTo_ex(cboRenterType, txtRenterCode(0), txtRenterCode(1), txtRenterName(0), txtRenterName(1), "ผู้เช่า", "ผู้เช่า (ถึง)", , eERR, False, False) Then
            mLock.UnlockUI
            If eERR = ERR_TYPE_FROM Then
               If txtRenterCode(0).Visible And txtRenterCode(0).Enabled Then
                  txtRenterCode(0).SetFocus
               End If
            Else
               If txtRenterCode(1).Visible And txtRenterCode(1).Enabled Then
                  txtRenterCode(1).SetFocus
               End If
            End If
            GoTo BEFORE_EXIT
   End If
      
   ValidateData = True
   
BEFORE_EXIT:
   Set cls = Nothing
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
   
   Dim sBUDGET_YEAR As String
   Dim sRENTER_TYPE As String
   Dim sSTATUS As String
   Dim sMonthFr As String
   Dim sMonthTo As String
   
   Dim remainAmt As String
   Dim wdAmt As String
   Dim orderNo As String
   Dim tmpStr As String
   
   Dim totDrAmt As Double
   Dim totCrAmt As Double
   Dim totRecoupAmt As Double
   Dim totCloseInvAmt As Double
   Dim totRemainAmt As Double
   Dim totWdAmt As Double
   
   totDrAmt = 0
   totCrAmt = 0
   totRecoupAmt = 0
   totCloseInvAmt = 0
   totRemainAmt = 0
   totWdAmt = 0
   
   LoadData = False
   
   sBUDGET_YEAR = txtYear.Text
   
   Select Case cboStatus.listindex
      Case 1
         sSTATUS = "Y"
      Case 2
         sSTATUS = "N"
      Case 3
         sSTATUS = "O"
      Case Else
         sSTATUS = "A"
   End Select
   
   Select Case cboRenterType.listindex
      Case 0
         sRENTER_TYPE = RENTER_TYPE_CODE_A
      Case 1
         sRENTER_TYPE = RENTER_TYPE_CODE_B
      Case 2
         sRENTER_TYPE = RENTER_TYPE_CODE_C
      Case 3
         sRENTER_TYPE = RENTER_TYPE_CODE_D
   End Select
   
   If cboMonth(0).Text <> "" Then
      Call GetIndexOfCboMonth(cboMonth(0), sMonthFr)
      sMonthFr = Format$(val(sMonthFr), "00")
   End If
   
   If cboMonth(1).Text <> "" Then
      Call GetIndexOfCboMonth(cboMonth(1), sMonthTo)
      sMonthTo = Format$(val(sMonthTo), "00")
   End If
  
   If sMonthFr <> "" And sMonthTo = "" Then sMonthTo = sMonthFr
   If txtRentYear(0).Text <> "" And txtRentYear(1).Text = "" Then txtRentYear(1).Text = txtRentYear(0).Text
     
   mCArray.Clear
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STATUS", sSTATUS) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_MM_FR", sMonthFr) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_MM_TO", sMonthTo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_YY_FR", Trim(txtRentYear(0).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_YY_TO", Trim(txtRentYear(1).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_ORG_CODE_FR", Unformat_Org(mskOrg(0).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_ORG_CODE_TO", Unformat_Org(mskOrg(1).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENTER_TYPE", sRENTER_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENTER_CODE_FR", Trim(txtRenterCode(0).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENTER_CODE_TO", Trim(txtRenterCode(1).Text)) Then GoTo BEFORE_EXIT
    
   If Not modUtil.CallService(gSaSc, "A2_SrhRentDebtor", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   RowCount = val(SASDGetValue(gSaSc, rcode, row_count))
   
   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, ColumnPipe, RowCount, COL.C_COUNT, rcode) Then
      GoTo BEFORE_EXIT
   End If
   
   Call cls.SetValue(COL.C_RENT_ORG_NAME, "RENT_ORG_NAME")
   Call cls.SetValue(COL.C_RENTER_NAME, "RENTER_NAME")
   Call cls.SetValue(COL.C_RECEIPT_ADDR1, "RECEIPT_ADDR1")
   Call cls.SetValue(COL.C_DEBIT_AMT, "DEBIT_AMT")
   Call cls.SetValue(COL.C_CREDIT_AMT, "CREDIT_AMT")
   Call cls.SetValue(COL.C_RECOUP_AMT, "RECOUP_AMT")
   Call cls.SetValue(COL.C_CLOSE_INV_AMT, "CLOSE_INV_AMT")
   Call cls.SetValue(COL.C_REMAIN_AMT, "REMAIN_AMT")
   Call cls.SetValue(COL.C_WITHDRAW_AMT, "WITHDRAW_AMT")
   Call cls.SetValue(COL.C_STATUS, "STATUS")
   Call cls.SetValue(COL.C_RENTER_ID, "RENTER_ID")
   Call cls.SetValue(COL.C_RENT_ORG_ID, "RENT_ORG_ID")
   Call cls.SetValue(COL.C_ORDER_NO, "ORDER_NO")
   
   For i = 0 To RowCount - 1
     orderNo = cls.GetValue(COL.C_ORDER_NO)
     
     If orderNo = "2" Then
            tmpStr = cls.GetValue(COL.C_RENT_ORG_NAME)
            tmpStr = cls.GetValue(COL.C_RENTER_NAME)
            tmpStr = cls.GetValue(COL.C_RECEIPT_ADDR1)
            pData(COL.C_RENT_ORG_NAME) = ""
            pData(COL.C_RENTER_NAME) = ""
            pData(COL.C_RECEIPT_ADDR1) = "รวม"
     Else
            pData(COL.C_RENT_ORG_NAME) = cls.GetValue(COL.C_RENT_ORG_NAME)
            pData(COL.C_RENTER_NAME) = cls.GetValue(COL.C_RENTER_NAME)
            pData(COL.C_RECEIPT_ADDR1) = cls.GetValue(COL.C_RECEIPT_ADDR1)
     End If
   
   
      pData(COL.C_DEBIT_AMT) = Format_Money(cls.GetValue(COL.C_DEBIT_AMT))
      pData(COL.C_CREDIT_AMT) = Format_Money(cls.GetValue(COL.C_CREDIT_AMT))
      pData(COL.C_RECOUP_AMT) = Format_Money(cls.GetValue(COL.C_RECOUP_AMT))
      pData(COL.C_CLOSE_INV_AMT) = Format_Money(cls.GetValue(COL.C_CLOSE_INV_AMT))
      
      remainAmt = cls.GetValue(COL.C_REMAIN_AMT)
      wdAmt = cls.GetValue(COL.C_WITHDRAW_AMT)
      
      If orderNo = "2" Then
         totDrAmt = totDrAmt + val(Unformat_Money(pData(COL.C_DEBIT_AMT)))
         totCrAmt = totCrAmt + val(Unformat_Money(pData(COL.C_CREDIT_AMT)))
         totRecoupAmt = totRecoupAmt + val(Unformat_Money(pData(COL.C_RECOUP_AMT)))
         totCloseInvAmt = totCloseInvAmt + val(Unformat_Money(pData(COL.C_CLOSE_INV_AMT)))
         totRemainAmt = totRemainAmt + val(remainAmt)
         totWdAmt = totWdAmt + val(wdAmt)
      End If
      
      pData(COL.C_REMAIN_AMT) = Format_Number(remainAmt)
      pData(COL.C_WITHDRAW_AMT) = Format_Money(wdAmt)
      
      If orderNo = "1" Then
            If (val(remainAmt) = 0 And val(wdAmt) = 0) Then
               pData(COL.C_STATUS) = "ชำระครบแล้ว"
            ElseIf val(remainAmt) > 0 Then
               pData(COL.C_STATUS) = "ค้างชำระ"
            ElseIf val(wdAmt) > 0 Then
               pData(COL.C_STATUS) = "ชำระเกิน"
            End If
      Else
        pData(COL.C_STATUS) = ""
      End If
      
      pData(COL.C_RENTER_ID) = cls.GetValue(COL.C_RENTER_ID)
      pData(COL.C_RENT_ORG_ID) = cls.GetValue(COL.C_RENT_ORG_ID)
   
      mCArray.Add pData
   Next i
  
   pData(COL.C_RENT_ORG_NAME) = ""
   pData(COL.C_RENTER_NAME) = ""
   pData(COL.C_RECEIPT_ADDR1) = "รวมทั้งสิ้น"
   pData(COL.C_DEBIT_AMT) = Format_Money(str(totDrAmt))
   pData(COL.C_CREDIT_AMT) = Format_Money(str(totCrAmt))
   pData(COL.C_RECOUP_AMT) = Format_Money(str(totRecoupAmt))
   pData(COL.C_CLOSE_INV_AMT) = Format_Money(str(totCloseInvAmt))
   pData(COL.C_REMAIN_AMT) = Format_Number(str(totRemainAmt))
   pData(COL.C_WITHDRAW_AMT) = Format_Money(str(totWdAmt))
   pData(COL.C_STATUS) = ""
   pData(COL.C_RENTER_ID) = ""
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

Private Sub cboMonth_Click(Index As Integer)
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

   Call ClearGrid

   If cboRenterType.listindex = 4 Then
      txtRenterCode(0).Text = ""
      txtRenterCode(0).Locked = True
      cmdRenter(0).Enabled = False
      txtRenterCode(1).Text = ""
      txtRenterCode(1).Locked = True
      cmdRenter(1).Enabled = False
   Else
      txtRenterCode(0).Locked = False
      cmdRenter(0).Enabled = True
      txtRenterCode(1).Locked = False
      cmdRenter(1).Enabled = True
   End If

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
      cmdToFile.Enabled = True
      txtToFile.Locked = False
      txtToFile.Text = gAppPathReport & SCREEN_ID & ".csv"
   Else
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

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle

   Dim sCondition As String

   Load frmPreview

   Set clsRpt.VSPrinter = frmPreview.mSVSP
   Set clsRpt.initGrid = mCGridEx
   clsRpt.set_SCREEN_ID = SCREEN_ID
   clsRpt.set_TITLE_NAME = TITLE_NAME
   clsRpt.SET_ORIENTATION = orLandscape
   
   clsRpt.ColumnFormat = "4|4|4|3|3|3|3|3|3|2"

   sCondition = "เงื่อนไข: ปีงบประมาณ " & txtYear.Text

   If cboStatus.listindex <> 0 Then
      sCondition = sCondition & ", สถานะ " & cboStatus.Text
   End If

   If cboRenterType.listindex <> 4 Then
      sCondition = sCondition & ", ประเภทผู้เช่า " & cboRenterType.Text
   End If

   If cboMonth(0).Text <> "" Then
        sCondition = sCondition & ", ค่าเช่าประจำเดือน / ปี: " & cboMonth(0).Text & " " & txtRentYear(0).Text
        If cboMonth(1).Text <> "" And cboMonth(1).Text <> cboMonth(0).Text Then
            sCondition = sCondition & " ถึง " & cboMonth(1).Text & " " & txtRentYear(1).Text
        End If
   End If
   
   If mskOrg(0).Text <> gConstOrgFormat Then
       If mskOrg(1).Text <> gConstOrgFormat And mskOrg(1).Text <> mskOrg(0).Text Then
          sCondition = sCondition & ", ศูนย์ฯ ผู้ให้เช่า: " & mskOrg(0).Text & " - " & mskOrg(1).Text
       Else
         sCondition = sCondition & ", ศูนย์ฯ ผู้ให้เช่า: " & mskOrg(0).Text & " " & txtOrgName(0).Text
       End If
   End If

   If cboRenterType.listindex <> 4 Then sCondition = sCondition & ", ประเภทผู้เช่า: " & cboRenterType.Text
   
  If txtRenterCode(0).Text <> "" Then
       If txtRenterCode(1).Text <> "" And txtRenterCode(1).Text <> txtRenterCode(0).Text Then
          sCondition = sCondition & ", ผู้เช่า: " & txtRenterCode(0).Text & " - " & txtRenterCode(1).Text
       Else
         sCondition = sCondition & ", ผู้เช่า: " & txtRenterCode(0).Text & " " & txtRenterName(0).Text
       End If
   End If

   clsRpt.set_CONDITION = sCondition
   
   If chkToFile.value Then
      If Not ValidateFileName(Trim$(txtToFile.Text)) Then Unload frmPreview: GoTo BEFORE_EXIT
      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.FileName = Trim$(txtToFile.Text)
      Call frmPreview.mSVSP.OpenSaveFile
   Else
      frmPreview.mSVSP.SaveFile = False
   End If

   If Not clsRpt.Previews(mErrCode) Then GoTo BEFORE_EXIT
    
   Call Openform_Child(frmPreview, frmMain.hwnd, True)
  
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrint_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdRenter_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim cls As clsRenter
   Set cls = New clsRenter
   
   If Not OnCmdRenterClick(txtRenterCode(Index), txtRenterName(Index), cboRenterType, cls) Then
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   Set cls = Nothing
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
      grdData.TabStop = False
      If txtYear.Visible And txtYear.Enabled Then
         txtYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   mLock.UnlockUI
   grdData.TabStop = True
   cmdPrint.Enabled = True
   chkToFile.Enabled = True
   If grdData.Visible And grdData.Enabled Then
      grdData.SetFocus
   End If
   cmdDetail.Enabled = True
   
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
   If txtYear.Visible And txtYear.Enabled Then
      txtYear.SetFocus
   End If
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
   err.Raise gErrhandler.LastErrNo, "Form_Activate", gErrhandler.LastErrMsg
End Sub

'==================================== Button ====================================

Private Sub cmdDetail_Click()
On Error GoTo ErrHandle
Dim frm As frmACCS243
Dim rentMonthFr As String
Dim rentMonthTo As String
Dim sMonthFr As String
Dim sMonthTo As String
Dim sRentOrgId As String

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmACCS243
   
    If cboMonth(0).Text <> "" Then
      Call GetIndexOfCboMonth(cboMonth(0), sMonthFr)
      sMonthFr = Format$(val(sMonthFr), "00")
      rentMonthFr = cboMonth(0).Text & " " & txtRentYear(0).Text
   End If
   
   If cboMonth(1).Text <> "" Then
      Call GetIndexOfCboMonth(cboMonth(1), sMonthTo)
      sMonthTo = Format$(val(sMonthTo), "00")
      rentMonthTo = cboMonth(1).Text & " " & txtRentYear(1).Text
   End If
   
   sRentOrgId = mCArray(grdData.Row, COL.C_RENT_ORG_ID)
   
   frm.P_BUDGET_YEAR = txtYear.Text
   frm.P_RENT_ORG_ID = sRentOrgId
   frm.P_RENTER_ID = mCArray(grdData.Row, COL.C_RENTER_ID)
   frm.P_YYYY_MM_FR = Trim(txtRentYear(0).Text) & sMonthFr
   frm.P_YYYY_MM_TO = Trim(txtRentYear(1).Text) & sMonthTo
   frm.P_YY_MM_NAME_FR = rentMonthFr
   frm.P_YY_MM_NAME_TO = rentMonthTo
   
   frm.P_DEBIT = mCArray(grdData.Row, COL.C_DEBIT_AMT)
   frm.P_CREDIT = mCArray(grdData.Row, COL.C_CREDIT_AMT)
   frm.P_RECOUP_AMT = mCArray(grdData.Row, COL.C_RECOUP_AMT)
   frm.P_CLOSE_INV_AMT = mCArray(grdData.Row, COL.C_CLOSE_INV_AMT)
   frm.P_AMOUNT = mCArray(grdData.Row, COL.C_REMAIN_AMT)
   frm.P_WITHDRAW = mCArray(grdData.Row, COL.C_WITHDRAW_AMT)
   frm.P_RENT_ORG_NAME = mCArray(grdData.Row, COL.C_RENT_ORG_NAME)
   frm.P_RENTER_NAME = mCArray(grdData.Row, COL.C_RENTER_NAME)
   frm.P_RENT_ORG_ID = mCArray(grdData.Row, COL.C_RENT_ORG_ID)
   
   Call Openform_Child(frm, frmMain.hwnd, True)
'   Unload Me

BEFORE_EXIT:
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDetail_Click")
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


Private Sub grdData_Click()
On Error GoTo ErrHandle
   Call mLock.LockFilling
   If grdData.ItemCount = 0 Or mCArray.ItemCount = 0 Then
         cmdDetail.Enabled = False
         GoTo BEFORE_EXIT
   Else
      If mCArray(grdData.Row, COL.C_RENTER_ID) <> "" Then
         cmdDetail.Enabled = True
      Else
         cmdDetail.Enabled = False
      End If
   End If
     
BEFORE_EXIT:
   Call mLock.UnLockFilling
   Exit Sub
ErrHandle:
   Call mLock.UnLockFilling
   Call gErrhandler.LogError(MODULE_NAME, "grdData_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_Change(Index As Integer)
On Error GoTo ErrHandle
   
   mskOrg(Index).tag = ""
   txtOrgName(Index).Text = ""
   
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
   
   mskOrg(Index).Text = cls.org_fullcode
   mskOrg(Index).tag = cls.ORG_ID
   txtOrgName(Index).Text = cls.org_name
      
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

Private Sub txtRenterCode_Change(Index As Integer)
On Error GoTo ErrHandle

   txtRenterCode(Index).tag = ""
   txtRenterName(Index).Text = ""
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

Private Sub txtRenterCode_GotFocus(Index As Integer)
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtRenterCode(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRenterCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRenterCode_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim cls As clsRenter
   Set cls = New clsRenter
   
   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If txtRenterCode(Index).Text = "" Then
      GoTo BEFORE_EXIT
   End If
   
   If Not AccGetRenter(cboRenterType, txtRenterCode(Index), txtRenterName(Index), cls) Then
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

Private Sub txtRentYear_Change(Index As Integer)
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
