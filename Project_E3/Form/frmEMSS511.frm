VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmEMSS511 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   $"frmEMSS511.frx":0000
   ClientHeight    =   7245
   ClientLeft      =   1785
   ClientTop       =   1350
   ClientWidth     =   12150
   LinkTopic       =   "Form2"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7245
   ScaleWidth      =   12150
   ShowInTaskbar   =   0   'False
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   8460
      Top             =   6375
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.CommandButton cmdCopyBudgetFrame 
      Caption         =   "คัดลอกข้อมูล"
      Height          =   345
      Left            =   3540
      TabIndex        =   33
      Top             =   6450
      Width           =   1100
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   345
      Left            =   4680
      TabIndex        =   25
      Top             =   6450
      Width           =   1100
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   1815
      Left            =   120
      TabIndex        =   10
      Top             =   4560
      Width           =   11475
      Begin VB.CommandButton cmdFindRentGroupCode 
         Caption         =   "..."
         Height          =   300
         Left            =   3420
         TabIndex        =   29
         TabStop         =   0   'False
         Top             =   570
         Width           =   300
      End
      Begin EMS.SmartTextBox txtReMark 
         Height          =   315
         Left            =   5850
         TabIndex        =   3
         Top             =   960
         Width           =   3795
         _ExtentX        =   6694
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
      Begin VB.CommandButton cmdFind 
         Caption         =   "..."
         Height          =   300
         Left            =   3420
         TabIndex        =   22
         TabStop         =   0   'False
         Top             =   180
         Width           =   300
      End
      Begin EMS.SmartTextBox txtNote 
         Height          =   300
         Left            =   3780
         TabIndex        =   11
         TabStop         =   0   'False
         Top             =   180
         Width           =   3735
         _ExtentX        =   6588
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   0
         MultiLine       =   -1  'True
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
         ForeColor       =   -2147483630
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
      Begin EMS.SmartTextBox txtMachineType 
         Height          =   315
         Left            =   2880
         TabIndex        =   1
         Top             =   173
         Width           =   495
         _ExtentX        =   873
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         InputStyle      =   1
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
      Begin EMS.SmartTextBox txtMachineBrand 
         Height          =   315
         Left            =   2880
         TabIndex        =   2
         Top             =   960
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         InputStyle      =   3
         MaxValue        =   0
         MaxLength       =   22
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
         TabIndex        =   12
         TabStop         =   0   'False
         Top             =   1410
         Width           =   1605
         _ExtentX        =   2831
         _ExtentY        =   556
         BorderWidth     =   0
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   "01/10/2546 08:30:00"
         Id              =   ""
         ForeColor       =   -2147483630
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
      Begin EMS.SmartTextBox txtUpdater 
         Height          =   315
         Left            =   6720
         TabIndex        =   13
         TabStop         =   0   'False
         Top             =   1410
         Width           =   1620
         _ExtentX        =   2858
         _ExtentY        =   556
         BorderWidth     =   0
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   "LOGIN_NAME"
         Id              =   ""
         ForeColor       =   -2147483630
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
         Left            =   3600
         TabIndex        =   14
         TabStop         =   0   'False
         Top             =   1410
         Width           =   1605
         _ExtentX        =   2831
         _ExtentY        =   556
         BorderWidth     =   0
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   "01/10/2546 08:30:00"
         Id              =   ""
         ForeColor       =   -2147483630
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
      Begin EMS.SmartTextBox txtCreater 
         Height          =   315
         Left            =   960
         TabIndex        =   15
         TabStop         =   0   'False
         Top             =   1410
         Width           =   1620
         _ExtentX        =   2858
         _ExtentY        =   556
         BorderWidth     =   0
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   "LOGIN_NAME"
         Id              =   ""
         ForeColor       =   -2147483630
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
         Height          =   300
         Left            =   3780
         TabIndex        =   30
         TabStop         =   0   'False
         Top             =   570
         Width           =   3735
         _ExtentX        =   6588
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   0
         MultiLine       =   -1  'True
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
         ForeColor       =   -2147483630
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
         Left            =   2880
         TabIndex        =   31
         Top             =   570
         Width           =   495
         _ExtentX        =   873
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         InputStyle      =   1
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
      Begin VB.Label lblRentGroupCode 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสกลุ่มเครื่องจักรกล"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1335
         TabIndex        =   32
         Top             =   630
         Width           =   1500
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเหตุ "
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   2
         Left            =   5130
         TabIndex        =   24
         Top             =   1020
         Width           =   720
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "(บาท)"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   0
         Left            =   4440
         TabIndex        =   23
         Top             =   1020
         Width           =   375
      End
      Begin VB.Label lblMachineType 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสเครื่องจักรกล"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1635
         TabIndex        =   21
         Top             =   233
         Width           =   1200
      End
      Begin VB.Label lblMachineBrand 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วงเงินซ่อมปรับปรุงสภาพ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1140
         TabIndex        =   20
         Top             =   1020
         Width           =   1695
      End
      Begin VB.Label lblUpdater 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้แก้ไข"
         Height          =   195
         Left            =   6105
         TabIndex        =   19
         Top             =   1410
         Width           =   510
      End
      Begin VB.Label lblUpdateDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่แก้ไข"
         Height          =   195
         Left            =   8775
         TabIndex        =   18
         Top             =   1410
         Width           =   720
      End
      Begin VB.Label lblCreateDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่สร้าง"
         Height          =   195
         Left            =   2850
         TabIndex        =   17
         Top             =   1410
         Width           =   645
      End
      Begin VB.Label lblCreater 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้สร้าง"
         Height          =   195
         Left            =   420
         TabIndex        =   16
         Top             =   1410
         Width           =   435
      End
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   345
      Left            =   10470
      TabIndex        =   8
      Top             =   6450
      Width           =   1125
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   345
      Left            =   9330
      TabIndex        =   7
      Top             =   6450
      Width           =   1125
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   345
      Left            =   2400
      TabIndex        =   6
      Top             =   6450
      Width           =   1100
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   345
      Left            =   1260
      TabIndex        =   5
      Top             =   6450
      Width           =   1100
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   345
      Left            =   120
      TabIndex        =   4
      Top             =   6450
      Width           =   1100
   End
   Begin GridEX20.GridEX grdEX 
      Height          =   3975
      Left            =   120
      TabIndex        =   0
      Top             =   510
      Width           =   11445
      _ExtentX        =   20188
      _ExtentY        =   7011
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      MethodHoldFields=   -1  'True
      AllowColumnDrag =   0   'False
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   7
      Column(1)       =   "frmEMSS511.frx":0005
      Column(2)       =   "frmEMSS511.frx":0111
      Column(3)       =   "frmEMSS511.frx":0229
      Column(4)       =   "frmEMSS511.frx":0335
      Column(5)       =   "frmEMSS511.frx":0435
      Column(6)       =   "frmEMSS511.frx":0539
      Column(7)       =   "frmEMSS511.frx":063D
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS511.frx":0749
      FormatStyle(2)  =   "frmEMSS511.frx":08A5
      FormatStyle(3)  =   "frmEMSS511.frx":0955
      FormatStyle(4)  =   "frmEMSS511.frx":0A09
      FormatStyle(5)  =   "frmEMSS511.frx":0AE1
      FormatStyle(6)  =   "frmEMSS511.frx":0B99
      ImageCount      =   0
      PrinterProperties=   "frmEMSS511.frx":0C79
   End
   Begin VB.CommandButton cmdExit 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ออก"
      Height          =   345
      Left            =   10470
      TabIndex        =   9
      Top             =   6450
      Width           =   1125
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   675
      Left            =   120
      TabIndex        =   26
      Top             =   -30
      Width           =   11445
      Begin EMS.SmartTextBox txtBudgetYear 
         Height          =   315
         Left            =   1110
         TabIndex        =   27
         Top             =   150
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
         DisableForeColor=   0
         MaxValue        =   0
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
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   210
         TabIndex        =   28
         Top             =   180
         Width           =   870
      End
   End
   Begin VB.Frame fraToFile 
      BackColor       =   &H00FFFFFF&
      Height          =   525
      Left            =   5820
      TabIndex        =   34
      Top             =   6360
      Width           =   4575
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Height          =   315
         Left            =   4140
         TabIndex        =   37
         Top             =   150
         Width           =   345
      End
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1080
         TabIndex        =   36
         Top             =   150
         Width           =   2985
         _ExtentX        =   5265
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
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลงไฟล์"
         Height          =   255
         Left            =   60
         TabIndex        =   35
         Top             =   180
         Width           =   1155
      End
   End
End
Attribute VB_Name = "frmEMSS511"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME = "frmEMSS511"
Private Const SCREEN_ID = "EMSS511-C"
Private Const FORM_TITLE = "กำหนดกรอบวงเงินการปรับปรุงสภาพ"
Private mLock As New clsLockUI
Private errcode As Long

Private Type TypeMode
   Mode As Enum_ScrMode
End Type

Private mScreenMode As TypeMode
Private mServiceName As String

Dim mCArray As CGrdArray
Dim mCGridEx As CGridEX

Private Const CONST_COL_COUNT = 10

Private Const CONST_EQ_TYPE_CODE = 0 'รหัสประเภทเครื่องจักรกล
Private Const CONST_EQ_TYPE_NAME = 1 'ชื่อประเภทเครื่องจักรกล

Private Const CONST_RENT_GROUP_CODE = 2   'รหัสกลุ่มเครื่องจักร
Private Const CONST_RENT_GROUP_NAME = 3   'ชื่อกลุ่มเครื่องจักร

Private Const CONST_AMOUNT = 4   'วงเงินการซ่อมปรับปรุงสภาพ
Private Const CONST_REMARK = 5   'หมายเหตุ
Private Const CONST_CREATE_USER = 6 'ผู้สร้าง
Private Const CONST_CREATE_DATETIME = 7 'วันที่สร้าง
Private Const CONST_UPDATE_USER = 8 'ผู้ปรับปรุง
Private Const CONST_UPDATE_DATETIME = 9   'วันที่ปรับปรุง

Private Sub chkToFile_Click()
On Error GoTo ErrHandle

   Call OnChkToFileClick

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkToFile_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCopyBudgetFrame_Click()
On Error GoTo ErrHandle
Dim frm As frmCopyBudgetFrame
Dim sBudgetYearFrom As String
Dim sBudgetYearTo As String

Set frm = New frmCopyBudgetFrame

   frm.show vbModal
   
   If Not frm.P_SELECT_OK Then Set frm = Nothing:  GoTo BEFORE_EXIT
      
   sBudgetYearFrom = frm.P_BUDGET_YEAR_FROM
   sBudgetYearTo = frm.P_BUDGET_YEAR_TO
      
Set frm = Nothing

Dim pSASD As Long
Dim rcode As Long

   '------------- COPY PART -------------
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR_FR", sBudgetYearFrom) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR_TO", sBudgetYearTo) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, "E5_CopyBudgetFrame", pSASD, rcode, CALL_SERVICE_TIMEOUT, Add_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSASc, rcode) Then GoTo BEFORE_EXIT
   
   
   '------------- LIST PART -------------
   
   txtBudgetYear.Text = sBudgetYearTo
   
   If Not LoadData(errcode, "2") Then
      mScreenMode.Mode = Initial
      Call SetMode(Me, mScreenMode.Mode)
      Call SetLocalMode(mScreenMode.Mode)
      GoTo BEFORE_EXIT
   End If
   
   mScreenMode.Mode = Ready
   Call SetMode(Me, mScreenMode.Mode)
   Call SetLocalMode(mScreenMode.Mode)
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Sub
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "cmdCopyBudgetFrame_Click")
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

Dim iRow As Long

If grdEX.row > 0 Then
   If mCArray.ItemCount > 0 Then
      iRow = grdEX.row
      
      If MsgBox(GetMsg(Delete_Data_Confirm, "กำหนดกรอบวงเงินการปรับปรุงสภาพ"), vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then GoTo BEFORE_EXIT
         If Not Delete_ToDB Then GoTo BEFORE_EXIT
         mCArray.Remove grdEX.RowIndex(grdEX.row)
         mCGridEx.Rebind
         If grdEX.ItemCount = 0 Then
            mScreenMode.Mode = Initial
            Call ClearDetailField
         Else
            mScreenMode.Mode = Ready
           grdEX.row = iRow
         End If
         
         Call SetMode(Me, mScreenMode.Mode)
         Call SetLocalMode(mScreenMode.Mode)
         
         Call FillData
         Call Chk_Enable_Cmd
   End If
End If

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

Private Function Delete_ToDB() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sCode As String
Dim sData As String

Dim in_RENT_GROUP_CODE As String
Dim in_BUDGET_YEAR As String

   Delete_ToDB = False
   sCode = Trim$(mCArray.data(grdEX.RowIndex(grdEX.row), CONST_EQ_TYPE_CODE))
   in_BUDGET_YEAR = Trim$(txtBudgetYear.Text)
   in_RENT_GROUP_CODE = Trim$(mCArray.data(grdEX.RowIndex(grdEX.row), CONST_RENT_GROUP_CODE))
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", in_BUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE", sCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RENT_GROUP_CODE", in_RENT_GROUP_CODE) Then GoTo BEFORE_EXIT
   
   mServiceName = "E5_DelBudgetFrame"
   If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   If rcode <= 0 Then
      Call GetResMsg(ERR_CODE_DELETE_FAIL, , mServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
      Call EndProgram
      GoTo BEFORE_EXIT
   End If
   
   sData = gSASc.SASDGetValue(rcode, RET_CODE)
   If val(sData) = RET_INVALID_PRECONDITION Or val(sData) = RET_DUPLICATE_DATA Then
      sData = gSASc.SASDGetValue(rcode, "RET_MSG_TH")
      Call GetResMsg(0, GetMsg(Delete_Data_Fail, sData), , vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSASc.SASDGetValue(rcode, RET_MSG)
      Call GetResMsg(ERR_CODE_DELETE_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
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

Private Function Insert_ToDB() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim in_BUDGET_YEAR As String, in_EQ_TYPE_CODE As String, in_AMOUNT As String, in_REMARK As String
Dim sData As String

Insert_ToDB = False

   in_BUDGET_YEAR = Trim$(txtBudgetYear.Text)
   in_EQ_TYPE_CODE = Trim$(txtMachineType.Text)
   in_AMOUNT = Format_Number(Trim$(txtMachineBrand.Text), 2, False)
   in_REMARK = Trim$(txtReMark.Text)
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", in_BUDGET_YEAR) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE", in_EQ_TYPE_CODE) Then GoTo BEFORE_EXIT
   
   '------------------------------------------------------------------------------------------
   Dim in_RENT_GROUP_CODE As String
   in_RENT_GROUP_CODE = Trim$(txtRentGroupCode.Text)
   If Not SASDAddVar(gSASc, pSASD, "RENT_GROUP_CODE", in_RENT_GROUP_CODE) Then GoTo BEFORE_EXIT
   '------------------------------------------------------------------------------------------
   
   If Not SASDAddVar(gSASc, pSASD, "AMOUNT", in_AMOUNT) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "REMARK", in_REMARK) Then GoTo BEFORE_EXIT
   
   mServiceName = "E5_InsBudgetFrame"
   If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
   
   sData = gSASc.SASDGetValue(rcode, RET_CODE)
   If val(sData) = RET_DUPLICATE_DATA Then
      sData = gSASc.SASDGetValue(rcode, "RET_MSG")
      Call GetResMsg(0, GetMsg(Add_Data_Fail, "รหัสเครื่องจักรกล ซ้ำ"), sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSASc.SASDGetValue(rcode, RET_MSG)
      Call GetResMsg(ERR_CODE_ADD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If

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
Dim in_BUDGET_YEAR As String, in_EQ_TYPE_CODE As String, in_AMOUNT As String, in_REMARK As String
Dim sData As String

Update_ToDB = False

   in_EQ_TYPE_CODE = Trim$(txtMachineType.Text)
   in_AMOUNT = Format_Number(Trim$(txtMachineBrand.Text), 2, False)
   in_REMARK = Trim$(txtReMark.Text)
   in_BUDGET_YEAR = Trim$(txtBudgetYear.Text)
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", in_BUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE", in_EQ_TYPE_CODE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "AMOUNT", in_AMOUNT) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "REMARK", in_REMARK) Then GoTo BEFORE_EXIT
   
   '------------------------------------------------------------------------------------------
   Dim in_RENT_GROUP_CODE As String
   in_RENT_GROUP_CODE = Trim$(txtRentGroupCode.Text)
   If Not SASDAddVar(gSASc, pSASD, "RENT_GROUP_CODE", in_RENT_GROUP_CODE) Then GoTo BEFORE_EXIT
   '------------------------------------------------------------------------------------------

   mServiceName = "E5_UpdBudgetFrame"
   If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   sData = gSASc.SASDGetValue(rcode, RET_CODE)
   If val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSASc.SASDGetValue(rcode, RET_MSG)
      Call GetResMsg(ERR_CODE_ADD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
   
Update_ToDB = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Update_ToDB")
   err.Raise gErrhandler.LastErrNo, "Update_ToDB", gErrhandler.LastErrMsg
End Function


Private Sub cmdFind_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Dim frm As frmEMSS814 'ค้นรหัสประเภท
Set frm = New frmEMSS814

   frm.gCase = gConstCaseTYPE_MACHINE
   frm.gSCREEN_ID = "EMSS814"
   frm.gTITLE_NAME = "ค้นหารหัสเครื่องจ้กรกล"
   
   Load frm
   
   If frm.gLoadForm Then
      frm.show vbModal
      If frm.gConfirm Then
         txtMachineType.Text = frm.gEQ_TYPE_CODE
         txtNote.Text = frm.gEQ_TYPE_NAME
      End If
   End If
   
   Unload frm
   
   mLock.UnlockUI
   If txtMachineType.Enabled Then txtMachineType.SetFocus
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFind_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFindRentGroupCode_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS139

   If Trim$(txtMachineType.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "รหัสเครื่องจักรกล"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtMachineType.Enabled Then txtMachineType.SetFocus
      GoTo BEFORE_EXIT
   End If

   Set frm = New frmEMSS139

   frm.EQ_TYPE_CODE = txtMachineType.Text
   frm.show vbModal

   If Not frm.SelectCancel Then
   
      txtRentGroupCode.Text = frm.RENT_GROUP_CODE
      txtRentGroupName.Text = frm.RENT_GROUP_NAME
      
   End If

   Set frm = Nothing

   mLock.UnlockUI
   If txtRentGroupCode.Visible And txtRentGroupCode.Enabled Then txtRentGroupCode.SetFocus

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdFindRentGroupCode_Click")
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

   Dim errcode As Long

   If Not PrintReport(errcode) Then GoTo BEFORE_EXIT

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

Private Function PrintReport(errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim clsReport As Object
Dim pVSP As SVSP
Dim pSuccess As Boolean

   PrintReport = False
   Load frmPreview
   Set clsReport = New clsRptEMSF511
   Set pVSP = frmPreview.mSVSP
   
   clsReport.P_BUDGET_YEAR = Trim$(txtBudgetYear.Text)
   
   clsReport.LET_VSP = pVSP
   
   If chkToFile.value Then
      pVSP.SaveFile = CBool(chkToFile.value)
      pVSP.filename = Trim$(txtToFile.Text)
      Call pVSP.OpenSaveFile
   Else
      pVSP.SaveFile = False
   End If
   
   pSuccess = clsReport.PrintReport

   If pSuccess Then
      Call Openform_Child(frmPreview, frmMain.hwnd, True)
   Else
      If Not frmPreview Is Nothing Then
         Unload frmPreview
      End If
   End If
   PrintReport = True
   
BEFORE_EXIT:
   Set clsReport = Nothing
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintReport")
   err.Raise gErrhandler.LastErrNo, "PrintReport", gErrhandler.LastErrMsg
End Function

Private Sub ClearField()
On Error GoTo ErrHandle

   mCArray.Clear
   mCGridEx.Rebind
   
   txtMachineType.Text = ""
   txtNote.Text = ""
   
   txtRentGroupCode.Text = ""
   txtRentGroupName.Text = ""
   
   txtMachineBrand.Text = ""
   txtReMark.Text = ""
   
   txtCreater.Text = ""
   txtCreateDate.Text = ""
   txtUpdater.Text = ""
   txtUpdateDate.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode(ScrMode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case (ScrMode)
      Case Initial
         txtBudgetYear.Enabled = True
      
         grdEX.Enabled = False
         
         txtMachineType.Enabled = False
         cmdFind.Enabled = False
         
         txtMachineBrand.Enabled = False
         
         txtRentGroupCode.Enabled = False
         cmdFindRentGroupCode.Enabled = False

         txtReMark.Enabled = False
         
         cmdCopyBudgetFrame.Visible = True: cmdCopyBudgetFrame.Enabled = True
         
         'ToFileFrame
         chkToFile.Enabled = False: Call OnChkToFileClick
         
         fraToFile.Enabled = False
         fraToFile.Visible = False
         
      Case Ready
         txtBudgetYear.Enabled = True
         
         grdEX.Enabled = True
         
         txtMachineType.Enabled = False
         cmdFind.Enabled = False
         
         txtMachineBrand.Enabled = False
         
         txtRentGroupCode.Enabled = False
         cmdFindRentGroupCode.Enabled = False

         txtReMark.Enabled = False
         
         cmdCopyBudgetFrame.Visible = True: cmdCopyBudgetFrame.Enabled = True
         
         'ToFileFrame
         chkToFile.Enabled = True: Call OnChkToFileClick
         
         fraToFile.Enabled = True
         fraToFile.Visible = True
      Case Add
         txtBudgetYear.Enabled = False
      
         grdEX.Enabled = False
         
         txtMachineType.Enabled = True
         cmdFind.Enabled = True
         
         txtMachineBrand.Enabled = True
         
         txtRentGroupCode.Enabled = True
         cmdFindRentGroupCode.Enabled = True

         txtReMark.Enabled = True
         
         cmdCopyBudgetFrame.Visible = False: cmdCopyBudgetFrame.Enabled = False
         
         'ToFileFrame
         chkToFile.Enabled = False
         Call OnChkToFileClick
         fraToFile.Visible = False
         
      Case Edit
         txtBudgetYear.Enabled = False
      
         grdEX.Enabled = False
         
         txtMachineType.Enabled = False
         cmdFind.Enabled = False
         
         txtMachineBrand.Enabled = True
         
         txtRentGroupCode.Enabled = False
         cmdFindRentGroupCode.Enabled = False

         txtReMark.Enabled = True
         
         cmdCopyBudgetFrame.Visible = False: cmdCopyBudgetFrame.Enabled = False
         
         'ToFileFrame
         chkToFile.Enabled = False: Call OnChkToFileClick
         
         fraToFile.Enabled = False
         fraToFile.Visible = False
      End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Function SelectFile() As Boolean
On Error GoTo ErrHandle

SelectFile = False

   cmdDialog.filename = ""
   cmdDialog.DialogTitle = "ระบุชื่อ File"
   cmdDialog.InitDir = gAppPathReport
   cmdDialog.Flags = cdlOFNOverwritePrompt
   cmdDialog.FILTER = "CSV (*.csv)|*.csv"
   cmdDialog.FilterIndex = 1
   cmdDialog.ShowSave
   If Trim$(cmdDialog.filename) <> "" Then
      txtToFile.Text = cmdDialog.filename
   End If

SelectFile = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectFile")
   err.Raise gErrhandler.LastErrNo, "SelectFile", gErrhandler.LastErrMsg
End Function

Private Sub OnChkToFileClick()
On Error GoTo ErrHandle

   If chkToFile.value Then
      txtToFile.Enabled = True
      txtToFile.Text = gAppPathReport & SCREEN_ID & ".csv"
      cmdToFile.Enabled = True
   Else
      txtToFile.Enabled = False
      txtToFile.Text = ""
      cmdToFile.Enabled = False
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnChkToFileClick")
   err.Raise gErrhandler.LastErrNo, "OnChkToFileClick", gErrhandler.LastErrMsg
End Sub


Private Sub cmdToFile_Click()
On Error GoTo ErrHandle

   If Not SelectFile Then GoTo BEFORE_EXIT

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
   If Not mLock.LockUI Then
      Exit Sub
   End If

   frmMain.cStatusBar1.FormNo = SCREEN_ID
   frmMain.lblScreenName.Caption = FORM_TITLE
   
   Call OnChkToFileClick
   Call HideMainMenu
   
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

Private Sub initGrid()
On Error GoTo ErrHandle

Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

   Call Grid_Init_Default(grdEX, False, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสเครื่องจักรกล", 25, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อเครื่องจักรกล", 45, jgexAlignLeft)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสกลุ่มเครื่องจักรกล", 30, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อกลุ่มเครื่องจักรกล", 40, jgexAlignLeft)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วงเงินซ่อมปรับรุงสภาพ", 30, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุ", 30, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้สร้าง", 30, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่สร้าง", 30, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้แก้ไข", 30, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่แก้ไข", 30, jgexAlignCenter)
   
   m_TotalWidth = 200
   
   Call CrateGrid(grdEX, m_GXColumns, m_TotalWidth)
   
   Set mCGridEx = New CGridEX
   Set mCArray = New CGrdArray
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdEX, mCArray, , False)
   
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ClearDetailField()

   txtMachineType.Text = ""
   txtMachineBrand.Text = ""
   
   txtRentGroupCode.Text = ""
   txtRentGroupName.Text = ""
   
   txtNote.Text = ""
   txtReMark.Text = ""
   
   txtCreater.Text = ""
   txtCreateDate.Text = ""
   txtUpdateDate.Text = ""
   txtUpdater.Text = ""

End Sub

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClearDetailField

   mScreenMode.Mode = Add
   Call SetMode(Me, mScreenMode.Mode)
   Call SetLocalMode(mScreenMode.Mode)
   
   mLock.UnlockUI
   txtMachineType.SetFocus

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
   
   mLock.UnlockUI
   If grdEX.ItemCount > 0 Then
      If grdEX.Enabled Then grdEX.SetFocus
      Call FillData
      mScreenMode.Mode = Ready
   Else
      mScreenMode.Mode = Initial
      Call ClearField
      
      Call SetHighLightTextBox(txtBudgetYear)
   End If
   
   Call SetMode(Me, mScreenMode.Mode)
   Call SetLocalMode(mScreenMode.Mode)
   
   mLock.UnlockUI
   txtBudgetYear.SetFocus
   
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

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   mScreenMode.Mode = Edit
   
   Call SetMode(Me, mScreenMode.Mode)
   Call SetLocalMode(mScreenMode.Mode)
   
   Call FillData
   
   mLock.UnlockUI
   If txtMachineBrand.Enabled Then txtMachineBrand.SetFocus
   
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

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim blnAdd As Boolean
   Dim sCode As String
   
   If mScreenMode.Mode = Add Then
      blnAdd = True
      sCode = Trim$(txtMachineType.Text)
   Else
      blnAdd = False
      sCode = Trim$(mCArray.data(grdEX.RowIndex(grdEX.row), CONST_EQ_TYPE_CODE))
   End If
   
   If Not ValidateData Then GoTo BEFORE_EXIT
   
   If blnAdd Then
      If Not Insert_ToDB Then GoTo BEFORE_EXIT
   Else
      If Not Update_ToDB Then GoTo BEFORE_EXIT
   End If
   If Not LoadData(errcode, "2") Then Call SET_ENABLE_UI(False, cmdExit.name):    GoTo BEFORE_EXIT
   
   If grdEX.ItemCount > 0 Then
      mScreenMode.Mode = Ready
   Else
      mScreenMode.Mode = Initial
   End If
   
   Call SetMode(Me, mScreenMode.Mode)
   Call SetLocalMode(mScreenMode.Mode)
   
   Call Set_Focus_Grid(blnAdd, sCode)
   Call FillData
   Call Chk_Enable_Cmd
   mLock.UnlockUI
   If grdEX.Enabled Then grdEX.SetFocus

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

Private Sub Set_Focus_Grid(ByVal blnAdd As Boolean, ByVal sData As String)
On Error GoTo ErrHandle
Dim lngResult As Long

lngResult = mCArray.FindItem(CONST_EQ_TYPE_CODE, sData)
If lngResult > 0 Then
   grdEX.row = lngResult
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Set_Focus_Grid")
   err.Raise gErrhandler.LastErrNo, "Set_Focus_Grid", gErrhandler.LastErrMsg
End Sub

Private Sub Chk_Enable_Cmd()
On Error GoTo ErrHandle

If grdEX.ItemCount > 0 Then
   cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
   cmdDelete.Enabled = cBoolTag(cmdDelete.tag)
Else
   cmdEdit.Enabled = False
   cmdDelete.Enabled = False
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Chk_Enable_Cmd")
   err.Raise gErrhandler.LastErrNo, "Chk_Enable_Cmd", gErrhandler.LastErrMsg
End Sub

Private Sub InitTabIndex()
On Error GoTo ErrHandle
Dim i As Integer

   txtBudgetYear.TabIndex = i: i = i + 1
   grdEX.TabIndex = i: i = i + 1
   txtMachineType.TabIndex = i: i = i + 1
   cmdFind.TabIndex = i: i = i + 1
   
   txtNote.TabIndex = i: i = i + 1
   
   txtRentGroupCode.TabIndex = i: i = i + 1
   cmdFindRentGroupCode.TabIndex = i: i = i + 1
   txtRentGroupName.TabIndex = i: i = i + 1
   
   txtMachineBrand.TabIndex = i: i = i + 1
   txtReMark.TabIndex = i: i = i + 1
   
   cmdAdd.TabIndex = i: i = i + 1
   cmdEdit.TabIndex = i: i = i + 1
   cmdDelete.TabIndex = i: i = i + 1
   cmdCopyBudgetFrame.TabIndex = i: i = i + 1
   
   cmdPrint.TabIndex = i: i = i + 1
   
   chkToFile.TabIndex = i: i = i + 1
   txtToFile.TabIndex = i: i = i + 1
   cmdToFile.TabIndex = i: i = i + 1

   cmdSave.TabIndex = i: i = i + 1
   cmdCancel.TabIndex = i: i = i + 1
   
   cmdExit.TabIndex = i: i = i + 1
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "setTabIndex")
   err.Raise gErrhandler.LastErrNo, "setTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
Set mLock = New clsLockUI
Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Me.tag = SCREEN_ID
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdPrint.tag = "PRINT"
   Call InitForm_Style(Me, True, True, True)
   Call initGrid
   Call InitTabIndex
   
   If Not LoadData(errcode) Then Call SET_ENABLE_UI(False, cmdExit.name): GoTo BEFORE_EXIT
   
   mScreenMode.Mode = Ready
   
   Call SetMode(Me, mScreenMode.Mode)
   Call SetLocalMode(mScreenMode.Mode)
   
   Call FillData
   Call Chk_Enable_Cmd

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

Private Sub SET_ENABLE_UI(ByVal pBlnEnabled As Boolean, Optional ByVal pNameNotEnabled As String)
On Error GoTo ErrHandle
Dim UI As control

For Each UI In Controls
   If TypeOf UI Is SmartTextBox Then
      UI.Enabled = pBlnEnabled
   ElseIf TypeOf UI Is CommandButton Then
      If Trim$(pNameNotEnabled) = UI.name Then
         UI.Enabled = Not pBlnEnabled
      Else
         UI.Enabled = pBlnEnabled
      End If
   ElseIf TypeOf UI Is CheckBox Then
      UI.Enabled = pBlnEnabled
   ElseIf TypeOf UI Is OptionButton Then
      UI.Enabled = pBlnEnabled
   ElseIf TypeOf UI Is GridEX Then
      UI.Enabled = pBlnEnabled
   End If
Next

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SET_ENABLE_UI")
   err.Raise gErrhandler.LastErrNo, "SET_ENABLE_UI", gErrhandler.LastErrMsg
End Sub

Private Function bSetUI(enScrMode As Enum_ScrMode) As Boolean
On Error GoTo ErrHandle
Dim UI As control
   Select Case enScrMode
      Case Enum_ScrMode.Initial
      
         cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
         cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
         cmdAdd.Visible = True
         cmdEdit.Visible = True
         cmdDelete.Visible = True
         cmdPrint.Visible = True
         cmdSave.Visible = False
         cmdCancel.Visible = False
         cmdExit.Visible = True
         grdEX.Enabled = True
         If grdEX.ItemCount > 0 Then
            cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
            cmdDelete.Enabled = cBoolTag(cmdDelete.tag)
         Else
            cmdEdit.Enabled = False
            cmdDelete.Enabled = False
         End If
         
         For Each UI In Controls
            If TypeOf UI Is SmartTextBox Then
               If Not UI.name = txtBudgetYear.name Then
                  UI.Locked = True
                  UI.TabStop = False
                  UI.Text = ""
                  UI.tag = ""
               End If
            ElseIf TypeOf UI Is CheckBox Then
               UI.Enabled = False
               UI.TabStop = False
               UI.value = 0
            ElseIf TypeOf UI Is CommandButton Then
               If UI.name = cmdFind.name Then
                  UI.Enabled = False
               End If
            End If
         Next
         
      Case Enum_ScrMode.Add
      
         cmdAdd.Enabled = False
         cmdEdit.Visible = False
         cmdDelete.Visible = False
         cmdPrint.Visible = False
         cmdSave.Visible = True
         cmdCancel.Visible = True
         cmdExit.Visible = False
         
         grdEX.Enabled = False
         For Each UI In Controls
            If TypeOf UI Is SmartTextBox Then
               If Not UI.name = txtBudgetYear.name Then
                  UI.Locked = False
                  UI.TabStop = True
                  UI.Text = ""
                  UI.tag = ""
               End If
            ElseIf TypeOf UI Is CheckBox Then
               UI.Enabled = True
               UI.TabStop = True
               UI.value = 0
            ElseIf TypeOf UI Is CommandButton Then
               If UI.name = cmdFind.name Then
                  UI.Enabled = True
               End If
            End If
         Next
         
         
      Case Enum_ScrMode.Edit
      
         cmdAdd.Visible = False
         cmdEdit.Enabled = False
         cmdDelete.Visible = False
         cmdPrint.Visible = False
         cmdSave.Visible = True
         cmdCancel.Visible = True
         cmdExit.Visible = False
         grdEX.Enabled = False
         For Each UI In Controls
            If TypeOf UI Is SmartTextBox Then
               If UI.name = txtBudgetYear.name Then
               ElseIf UI.name = txtMachineType.name Then
                  UI.Locked = True
                  UI.TabStop = False
               Else
                  UI.Locked = False
                  UI.TabStop = True
               End If
            ElseIf TypeOf UI Is CheckBox Then
                  UI.Enabled = True
                  UI.TabStop = True
            ElseIf TypeOf UI Is CommandButton Then
               If UI.name = cmdFind.name Then
                  UI.Enabled = False
               End If
            End If
         Next
         
   End Select
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "bSetUI")
   err.Raise gErrhandler.LastErrNo, "bSetUI", gErrhandler.LastErrMsg
End Function

Private Sub FillData()
On Error GoTo ErrHandle

   If mCArray.ItemCount > 0 Then
   '   If mScreenMode.Mode <> Add Then
      txtMachineType.Text = mCArray.data(grdEX.RowIndex(grdEX.row), CONST_EQ_TYPE_CODE)
      txtNote.Text = mCArray.data(grdEX.RowIndex(grdEX.row), CONST_EQ_TYPE_NAME)
        
      txtRentGroupCode.Text = mCArray(grdEX.RowIndex(grdEX.row), CONST_RENT_GROUP_CODE)
      txtRentGroupName.Text = mCArray(grdEX.RowIndex(grdEX.row), CONST_RENT_GROUP_NAME)
       
      txtMachineBrand.Text = Format_Number(mCArray.data(grdEX.RowIndex(grdEX.row), CONST_AMOUNT), 2, True)
      txtReMark.Text = mCArray.data(grdEX.RowIndex(grdEX.row), CONST_REMARK)
      txtCreater.Text = mCArray.data(grdEX.RowIndex(grdEX.row), CONST_CREATE_USER)
      txtCreateDate.Text = mCArray.data(grdEX.RowIndex(grdEX.row), CONST_CREATE_DATETIME)
      txtUpdater.Text = mCArray.data(grdEX.RowIndex(grdEX.row), CONST_UPDATE_USER)
      txtUpdateDate.Text = mCArray.data(grdEX.RowIndex(grdEX.row), CONST_UPDATE_DATETIME)
   '   End If
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData")
   err.Raise gErrhandler.LastErrNo, "FillData", gErrhandler.LastErrMsg
End Sub

Private Function LoadData(ByRef errcode As Long, Optional serviceOption As String = "1") As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
LoadData = False

mCArray.Clear

pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

mServiceName = "E5_LstBudgetFrame"

If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", serviceOption) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", IIf(txtBudgetYear.Text = "", gUser.Default_Budget_Year, txtBudgetYear.Text)) Then GoTo BEFORE_EXIT

If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
'If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT

sData = gSASc.SASDGetValue(rcode, RET_CODE)
If val(sData) = RET_DATA_NOT_FOUND Then
      '..............
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSASc.SASDGetValue(rcode, RET_MSG)
   Call GetResMsg(0, GetMsg(Load_Data_Fail), sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

sData = gSASc.SASDGetValue(rcode, ROW_COUNT)
RowCount = val(sData)

If val(RowCount) = 0 Then
   If MsgBox(("ไม่พบข้อมูล " & frmMain.lblScreenName.Caption & " ของปี " & txtBudgetYear.Text & " ต้องการเพิ่มหรือไม่"), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbYes Then
      mScreenMode.Mode = Add
      Call SetMode(Me, mScreenMode.Mode)
      Call SetLocalMode(mScreenMode.Mode)
      mLock.UnlockUI
      txtMachineType.SetFocus
      
      GoTo BEFORE_EXIT
   Else
      GoTo BEFORE_EXIT
   End If
End If

ReDim pData(CONST_COL_COUNT - 1) As String

txtBudgetYear.Text = SASDGetValue_Array(gSASc, rcode, "BUDGET_YEAR", 0)

For i = 0 To RowCount - 1
   
   pData(CONST_EQ_TYPE_CODE) = SASDGetValue_Array(gSASc, rcode, "EQ_TYPE_CODE", i)
   pData(CONST_EQ_TYPE_NAME) = SASDGetValue_Array(gSASc, rcode, "EQ_TYPE_NAME", i)
   
   pData(CONST_RENT_GROUP_CODE) = SASDGetValue_Array(gSASc, rcode, "RENT_GROUP_CODE", i)
   pData(CONST_RENT_GROUP_NAME) = SASDGetValue_Array(gSASc, rcode, "RENT_GROUP_NAME", i)
   
   pData(CONST_AMOUNT) = Format_Number(SASDGetValue_Array(gSASc, rcode, "AMOUNT", i), 2, True)
   pData(CONST_REMARK) = SASDGetValue_Array(gSASc, rcode, "REMARK", i)
   pData(CONST_CREATE_USER) = SASDGetValue_Array(gSASc, rcode, "CREATE_USER", i)
   pData(CONST_CREATE_DATETIME) = SASDGetValue_Array(gSASc, rcode, "CREATE_DATETIME", i)
   pData(CONST_UPDATE_USER) = SASDGetValue_Array(gSASc, rcode, "UPDATE_USER", i)
   pData(CONST_UPDATE_DATETIME) = SASDGetValue_Array(gSASc, rcode, "UPDATE_DATETIME", i)

   pData(CONST_CREATE_DATETIME) = ThaiDate(pData(CONST_CREATE_DATETIME))
   pData(CONST_UPDATE_DATETIME) = ThaiDate(pData(CONST_UPDATE_DATETIME))
   mCArray.Add pData
Next

mCGridEx.Rebind
LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

    If Not mCArray Is Nothing Then Set mCArray = Nothing
    If Not mCGridEx Is Nothing Then Set mCGridEx = Nothing
    If Not mLock Is Nothing Then Set mLock = Nothing
    Set frmEMSS511 = Nothing
    Call ShowMainMenu

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Sub grdEX_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call FillData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdEX_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBudgetYear_Change()
On Error GoTo ErrHandle
   
   Call ClearField
   
   mScreenMode.Mode = Initial
   Call SetMode(Me, mScreenMode.Mode)
   Call SetLocalMode(mScreenMode.Mode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBudgetYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBudgetYear_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   If Len(txtBudgetYear.Text) <> 4 Then GoTo BEFORE_EXIT

   mScreenMode.Mode = Initial
   Call SetMode(Me, mScreenMode.Mode)
   Call SetLocalMode(mScreenMode.Mode)
   
   Call ClearField
   Call SetLocalMode(mScreenMode.Mode)

   'If Not ValidateData Then GoTo BEFORE_EXIT
   If Not LoadData(errcode, "2") Then GoTo BEFORE_EXIT
   
   Call FillData
   
   mScreenMode.Mode = Ready
   Call SetMode(Me, mScreenMode.Mode)
   Call SetLocalMode(mScreenMode.Mode)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtBudgetYear_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMachineBrand_GotFocus()
On Error GoTo ErrHandle

Call SetReplaceFormatNumberTextBox(txtMachineBrand, 2, False)
Call SetHighLightTextBox(txtMachineBrand)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMachineBrand_GotFocus")
   err.Raise gErrhandler.LastErrNo, "txtMachineBrand_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtMachineBrand_LostFocus()
On Error GoTo ErrHandle

Call SetReplaceFormatNumberTextBox(txtMachineBrand, 2, True)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMachineBrand_LostFocus")
   err.Raise gErrhandler.LastErrNo, "txtMachineBrand_LostFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtMachineType_Change()
On Error GoTo ErrHandle

   txtNote.Text = ""
   
   txtRentGroupCode.Text = ""
   txtRentGroupName.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMachineType_Change")
   err.Raise gErrhandler.LastErrNo, "txtMachineType_Change", gErrhandler.LastErrMsg
End Sub

Private Sub txtMachineType_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtMachineType)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMachineType_GotFocus")
   err.Raise gErrhandler.LastErrNo, "txtMachineType_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtMachineType_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

If KeyCode = vbKeyReturn Then
   If Trim$(txtMachineType.Text) <> "" Then
      If Not Check_Type_machine(Trim$(txtMachineType.Text), "รหัสเครื่องจักรกล") Then GoTo BEFORE_EXIT
      If Not GetEQ_Type_Code(Trim$(txtMachineType.Text)) Then GoTo BEFORE_EXIT
   End If
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtMachineType_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function Check_Type_machine(ByVal pType As String, ByVal pCaption As String) As Boolean
On Error GoTo ErrHandle
Check_Type_machine = False
If Len(pType) <> 2 Then
   Call GetResMsg(0, GetMsg(Invalid_Data, pCaption, "[ตัวเลข 2 หลัก]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
End If
Check_Type_machine = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Check_Type_machine")
   err.Raise gErrhandler.LastErrNo, "Check_Type_machine", gErrhandler.LastErrMsg
End Function

Private Sub txtRemark_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtReMark)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtReMark_GotFocus")
   err.Raise gErrhandler.LastErrNo, "txtReMark_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Function GetEQ_Type_Code(ByVal sEQ_Type As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pData(1) As String
Dim mServiceName As String
GetEQ_Type_Code = False

   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE", sEQ_Type) Then GoTo BEFORE_EXIT
   
   mServiceName = "E1_GetEquipType"
   If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   sData = gSASc.SASDGetValue(rcode, "RET_CODE")
   If val(sData) = RET_DATA_NOT_FOUND Then
      txtNote.Text = ""
      Call GetResMsg(0, GetMsg(No_Data_Found, vbNewLine & " รหัสเครื่องจักรกลที่ระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSASc.SASDGetValue(rcode, "RET_MSG")
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
   
   pData(0) = SASDGetValue(gSASc, rcode, "EQ_TYPE_NAME")
   pData(1) = SASDGetValue(gSASc, rcode, "EQ_TYPE_NAME_EN")
   txtNote.Text = pData(0)
   
   GetEQ_Type_Code = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetEQ_Type_Code")
   err.Raise gErrhandler.LastErrNo, "GetEQ_Type_Code", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

ValidateData = False

   If Trim$(txtMachineType.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "รหัสเครื่องจักรกล"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtMachineType.Enabled Then txtMachineType.SetFocus
      GoTo BEFORE_EXIT
   Else
      If Not IsNumeric(txtMachineType.Text) Then
           Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสเครื่องจักรกล"), , vbExclamation, MSG_TITLE_EXCLAMATION)
           mLock.UnlockUI
           If txtMachineType.Enabled Then txtMachineType.SetFocus
           GoTo BEFORE_EXIT
      End If
      
      If Not Check_Type_machine(Trim$(txtMachineType.Text), "รหัสเครื่องจักรกล") Then
         mLock.UnlockUI
         If txtMachineType.Enabled Then txtMachineType.SetFocus
         GoTo BEFORE_EXIT
      End If
      
      If Not GetEQ_Type_Code(Trim$(txtMachineType.Text)) Then
         mLock.UnlockUI
         If txtMachineType.Enabled Then txtMachineType.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Trim$(txtRentGroupCode.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "รหัสกลุ่มเครื่องจักรกล"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtRentGroupCode.Visible And txtRentGroupCode.Enabled Then
         txtRentGroupCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   Else
      If Not GetRentGroupCode Then GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtMachineBrand.Text) = "" Then
      Call GetResMsg(ERR_CODE_DATA_NOT_NULL, "วงเงินซ่อมปรับปรุงสภาพ", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtMachineBrand.SetFocus
      GoTo BEFORE_EXIT
      
   Else
      If Not CheckNumberFloating(txtMachineBrand.Text, "99999999999999.99") Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "วงเงินซ่อมปรับปรุงสภาพ", " [ตัวเลขทคศนิยม 14,2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtMachineBrand.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub txtRentGroupCode_Change()
On Error GoTo ErrHandle

   txtRentGroupName.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRentGroupCode_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRentGroupCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   If Trim$(txtRentGroupCode.Text) = "" Then GoTo BEFORE_EXIT
   
   If Trim$(txtMachineType.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "รหัสเครื่องจักรกล"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtMachineType.Enabled Then txtMachineType.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtRentGroupCode.Text)) <> 2 Then GoTo BEFORE_EXIT

   If Not GetRentGroupCode Then GoTo BEFORE_EXIT

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRentGroupCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function GetRentGroupCode() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sServiceName As String

GetRentGroupCode = False

   sServiceName = "E2_GetRentGroup"

   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE", Trim$(txtMachineType.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RENT_GROUP_CODE", Trim$(txtRentGroupCode.Text)) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSASc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT
   
   txtRentGroupName.Text = SASDGetValue(gSASc, rcode, "RENT_GROUP_NAME")

GetRentGroupCode = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetRentGroupCode")
   err.Raise gErrhandler.LastErrNo, "GetRentGroupCode", gErrhandler.LastErrMsg
End Function
