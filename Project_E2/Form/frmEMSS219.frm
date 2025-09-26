VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form frmEMSS219 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7245
   ClientLeft      =   105
   ClientTop       =   105
   ClientWidth     =   11775
   LinkTopic       =   "Form1"
   ScaleHeight     =   7245
   ScaleWidth      =   11775
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   585
      Left            =   1500
      TabIndex        =   27
      Top             =   6480
      Width           =   6045
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File :"
         Height          =   285
         Left            =   120
         TabIndex        =   19
         Top             =   210
         Width           =   1095
      End
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Enabled         =   0   'False
         Height          =   375
         Left            =   5430
         TabIndex        =   21
         TabStop         =   0   'False
         Top             =   150
         Width           =   375
      End
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1230
         TabIndex        =   20
         TabStop         =   0   'False
         Top             =   180
         Width           =   4155
         _ExtentX        =   7329
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   14737632
         DisableForeColor=   16777215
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
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10200
      TabIndex        =   22
      Top             =   6570
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1995
      Left            =   120
      TabIndex        =   23
      Top             =   0
      Width           =   11475
      Begin EMS.SmartTextBox txtMfgYear 
         Height          =   315
         Left            =   2100
         TabIndex        =   15
         Top             =   1455
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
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
      Begin EMS.SmartTextBox txtToRentGroupName 
         Height          =   315
         Left            =   6870
         TabIndex        =   35
         TabStop         =   0   'False
         Top             =   1080
         Width           =   2055
         _ExtentX        =   3625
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
      Begin VB.CommandButton cmdToRentGroupCode 
         Caption         =   "..."
         Height          =   300
         Left            =   6440
         TabIndex        =   14
         TabStop         =   0   'False
         Top             =   1080
         Width           =   375
      End
      Begin EMS.SmartTextBox txtToRentGroupCode 
         Height          =   315
         Left            =   5760
         TabIndex        =   13
         Top             =   1080
         Width           =   615
         _ExtentX        =   1085
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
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
      Begin EMS.SmartTextBox txtFromRentGroupName 
         Height          =   315
         Left            =   3195
         TabIndex        =   33
         TabStop         =   0   'False
         Top             =   1060
         Width           =   2055
         _ExtentX        =   3625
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
      Begin VB.CommandButton cmdFromRentGroupCode 
         Caption         =   "..."
         Height          =   300
         Left            =   2760
         TabIndex        =   12
         TabStop         =   0   'False
         Top             =   1060
         Width           =   375
      End
      Begin EMS.SmartTextBox txtFromRentGroupCode 
         Height          =   315
         Left            =   2100
         TabIndex        =   11
         Top             =   1060
         Width           =   615
         _ExtentX        =   1085
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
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
      Begin EMS.SmartTextBox txtToEqTypeName 
         Height          =   315
         Left            =   6870
         TabIndex        =   31
         TabStop         =   0   'False
         Top             =   675
         Width           =   2055
         _ExtentX        =   3625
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
      Begin VB.CommandButton cmdToEqTypeCode 
         Caption         =   "..."
         Height          =   300
         Left            =   6440
         TabIndex        =   10
         TabStop         =   0   'False
         Top             =   680
         Width           =   375
      End
      Begin EMS.SmartTextBox txtToEqTypeCode 
         Height          =   315
         Left            =   5760
         TabIndex        =   9
         Top             =   680
         Width           =   615
         _ExtentX        =   1085
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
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
      Begin EMS.SmartTextBox txtFromEqTypeName 
         Height          =   315
         Left            =   3195
         TabIndex        =   29
         TabStop         =   0   'False
         Top             =   675
         Width           =   2055
         _ExtentX        =   3625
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
      Begin VB.CommandButton cmdFromEqTypeCode 
         Caption         =   "..."
         Height          =   300
         Left            =   2760
         TabIndex        =   8
         TabStop         =   0   'False
         Top             =   680
         Width           =   375
      End
      Begin EMS.SmartTextBox txtFromEqTypeCode 
         Height          =   315
         Left            =   2100
         TabIndex        =   7
         Top             =   680
         Width           =   615
         _ExtentX        =   1085
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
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
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   6720
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   300
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   1
         Left            =   8880
         Style           =   1  'Graphical
         TabIndex        =   6
         Top             =   300
         Width           =   375
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   9780
         TabIndex        =   16
         Top             =   270
         Width           =   1335
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   9780
         TabIndex        =   17
         Top             =   630
         Width           =   1335
      End
      Begin VB.CommandButton cmdDoh_id 
         Caption         =   "..."
         Height          =   300
         Left            =   3435
         Style           =   1  'Graphical
         TabIndex        =   1
         TabStop         =   0   'False
         Top             =   300
         Width           =   360
      End
      Begin MSMask.MaskEdBox mskDoh_no 
         Height          =   300
         Left            =   2100
         TabIndex        =   0
         Top             =   300
         Width           =   1245
         _ExtentX        =   2196
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   12
         Mask            =   "##-####-##-#"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   0
         Left            =   5400
         TabIndex        =   2
         Top             =   300
         Width           =   1245
         _ExtentX        =   2196
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   1
         Left            =   7560
         TabIndex        =   5
         Top             =   300
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label lblMfgYear 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ปี ค.ศ. ที่ผลิต"
         Height          =   255
         Left            =   1080
         TabIndex        =   36
         Top             =   1480
         Width           =   975
      End
      Begin VB.Label lblToRentGroup 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         Height          =   255
         Left            =   5400
         TabIndex        =   34
         Top             =   1100
         Width           =   255
      End
      Begin VB.Label lblFromRentGroup 
         BackColor       =   &H00FFFFFF&
         Caption         =   "กลุ่มเครื่องจักรกล"
         Height          =   255
         Left            =   720
         TabIndex        =   32
         Top             =   1100
         Width           =   1215
      End
      Begin VB.Label lblToEqType 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         Height          =   375
         Left            =   5400
         TabIndex        =   30
         Top             =   720
         Width           =   255
      End
      Begin VB.Label lblFromEqType 
         BackColor       =   &H00FFFFFF&
         Caption         =   "รหัสเครื่องจักรกล"
         Height          =   255
         Left            =   720
         TabIndex        =   28
         Top             =   720
         Width           =   1215
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่สิ้นสุดการเช่า"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4035
         TabIndex        =   26
         Top             =   345
         Width           =   1245
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   7320
         TabIndex        =   25
         Top             =   345
         Width           =   180
      End
      Begin VB.Label Label11 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "หมายเลขเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   420
         TabIndex        =   24
         Top             =   300
         Width           =   1560
      End
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   120
      TabIndex        =   18
      Top             =   6570
      Width           =   1335
   End
   Begin GridEX20.GridEX GridDetail 
      Height          =   4365
      Left            =   90
      TabIndex        =   4
      Top             =   2100
      Width           =   11475
      _ExtentX        =   20241
      _ExtentY        =   7699
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      PreviewRowLines =   3
      HeaderStyle     =   2
      MethodHoldFields=   -1  'True
      AllowColumnDrag =   0   'False
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      DataMode        =   99
      BackColorBkg    =   16777215
      ColumnHeaderHeight=   285
      IntProp1        =   0
      ColumnsCount    =   6
      Column(1)       =   "frmEMSS219.frx":0000
      Column(2)       =   "frmEMSS219.frx":014C
      Column(3)       =   "frmEMSS219.frx":0270
      Column(4)       =   "frmEMSS219.frx":0390
      Column(5)       =   "frmEMSS219.frx":04C4
      Column(6)       =   "frmEMSS219.frx":05EC
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmEMSS219.frx":0708
      FormatStyle(2)  =   "frmEMSS219.frx":07E8
      FormatStyle(3)  =   "frmEMSS219.frx":0944
      FormatStyle(4)  =   "frmEMSS219.frx":09F4
      FormatStyle(5)  =   "frmEMSS219.frx":0AA8
      FormatStyle(6)  =   "frmEMSS219.frx":0B80
      FormatStyle(7)  =   "frmEMSS219.frx":0C38
      ImageCount      =   0
      PrinterProperties=   "frmEMSS219.frx":0C58
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   7680
      Top             =   6600
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
End
Attribute VB_Name = "frmEMSS219"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS219"
Private Const SCREEN_ID = "EMSS219"
Private Const TITLE_NAME = "สืบค้นประวัติการขอเลิกเช่าเครื่องจักรกล"
Private mGridEX As CGridEX
Private mArray As CgrdArray

Private BUDGET_EQUIP_TYPE As String
Private mDOH_ID As String
Private mDohNo As String
Private mEqTypeCodeFrom As String
Private mEqTypeCodeTo As String
Private mRentGroupCodeFrom As String
Private mRentGroupCodeTo As String
'Private mMfgYear As String
Private mRentOrgCodeFrom As String
Private mRentOrgCodeTo As String

Private mClsReport As clsReport
Private Const FilterPic = "CSV (*.csv)|*.csv|Text (*.txt)|*.txt"
Private mErrCode As Long

Private Const CONST_C_DOC_NO = 0 'เลขที่ขอเลิกเช่า
Private Const CONST_DOH_NO = 1 'หมายเลขเครื่องจักรกล
'Private Const CONST_CANCEL_DATE = 1 'วันที่เลิกเช่า
Private Const CONST_CON_END_DATE = 2 'วันที่สิ้นสุดการเช่า
Private Const CONST_R_DOC_NO = 3 'เลขที่ขอเช่า
Private Const CONST_CON_EFF_DATE = 4 'วันที่ขอเช่า
'Private Const CONST_CON_END_DATE = 4 'วันที่สิ้นสุดการเช่า
Private Const CONST_CANCEL_CAUSE = 5 'ระยะเวลาให้เช่า
Private Const CONST_RENT_TIME = 6 'ระยะเวลาให้เช่า
Private Const CONST_FLAG_APPR = 7 'สถานะ
Private Const CONST_RENT_TYPE_CODE = 8
Private Const CONST_CON_EXP_DATE = 9
Private Const CONST_COL_COUNT = 10

Private Const CONST_MODE_EQ_TYPE_CODE_1 = "1"
Private Const CONST_MODE_EQ_TYPE_CODE_2 = "2"
Private Const CONST_MODE_RENT_GROUP_CODE_1 = "1"
Private Const CONST_MODE_RENT_GROUP_CODE_2 = "2"
Private Const CONST_MODE_RENT_GROUP_CODE_3 = "3"

Private Const F_APPR_YES = "Y"
Private Const F_APPR_NO = "N"
Private Const F_APPR_O = "O"
'Private Const F_APPR_ALL = "A"
Private Const N_APPR_YES = "อนุมัติแล้ว"
Private Const N_APPR_NO = "ยังไม่อนุมัติ"
Private Const N_APPR_O = "จัดทำข้อมูล"
'Private Const N_APPR_ALL = "ทั้งหมด"

Private Sub chkToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If chkToFile.value = CHECKED Then
      cmdToFile.Enabled = True
      txtToFile.Locked = False
      txtToFile.Text = gAppPathReport & SCREEN_ID & ".csv"
   Else
      cmdToFile.Enabled = False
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


Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearField
   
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
Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
            
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
      If TypeOf obj Is MaskEdBox Then
         If obj.Name = mskDoh_no.Name Then
            If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
               obj.Text = gConstMachineFormat9
            Else ' นอกเงินทุน
               obj.Text = gConstMachineFormat8
            End If
         Else
            obj.Text = gConstMskDate
         End If
      End If
   Next
   mArray.Clear
   mGridEX.Rebind
   mDOH_ID = ""
   cmdPrint.Enabled = False
   chkToFile.value = False
   Frame3.Enabled = False
   mLock.UnlockUI: If mskDoh_no.Enabled Then mskDoh_no.SetFocus
   
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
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
Private Sub cmdDoh_id_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS128
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Screen.MousePointer = vbHourglass
   Set frm = New frmEMSS128
   Load frm
   frm.show vbModal
   If Not frm.SelectCancel Then
      If Trim$(frm.DOH_NO) = "" Then Unload frm: GoTo BEFORE_EXIT
      mDohNo = frm.DOH_NO
      mskDoh_no.Text = mDohNo
      
      
      If Not GetDataintomskDoh_no Then GoTo BEFORE_EXIT
   End If
   mLock.UnlockUI: If mskDoh_no.Enabled Then mskDoh_no.SetFocus
   Unload frm
   Screen.MousePointer = vbDefault

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDoh_id_Click")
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

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim errcode As Long
   Dim tmpArray As CgrdArray
   Set tmpArray = New CgrdArray
   Call CloneCGridArray(mArray, tmpArray)


   Load frmPreview
      
   Set mClsReport = New clsRptEMSS219

   Set mClsReport.VSPrinter = frmPreview.mSVSP
   Set mClsReport.CGridArray = mArray
   If chkToFile.value Then
      If Not ValidateFileName(Trim$(txtToFile.Text)) Then
         GoTo BEFORE_EXIT
      End If
      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.filename = Trim$(txtToFile.Text)
      Call frmPreview.mSVSP.OpenSaveFile
   Else
      frmPreview.mSVSP.SaveFile = False
   End If

   If Not mClsReport.Previews(mErrCode) Then GoTo BEFORE_EXIT
   Call Openform_Child(frmPreview, frmMain.hWnd, True)
   
BEFORE_EXIT:
   Set tmpArray = Nothing
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not mClsReport Is Nothing Then Set mClsReport = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Set tmpArray = Nothing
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

   Call MycmdSearch_Click
    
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

Private Sub MycmdSearch_Click()
On Error GoTo ErrHandle

   If Not Validate_Data Then mArray.Clear: mGridEX.Rebind: GoTo BEFORE_EXIT
   'If Not LoadData Then mArray.Clear: mGridEX.Rebind: cmdPrint.Enabled = False: chkToFile.value = False: Frame3.Enabled = False: GoTo BEFORE_EXIT
   Call LoadData
   cmdPrint.Enabled = True
   Frame3.Enabled = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MycmdSearch_Click")
   Err.Raise gErrhandler.LastErrNo, "MycmdSearch_Click", gErrhandler.LastErrMsg
End Sub

'Private Sub cmdToFile_Click()
'On Error GoTo ErrHandle
'   If Not mLock.LockUI Then
'      Exit Sub
'   End If
'
'   Call SelectFile
'   DoEvents
'   frmMain.lblScreenName.Caption = TITLE_NAME
'   frmMain.cStatusBar1.FormNo = SCREEN_ID
'
'BEFORE_EXIT:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Exit Sub
'ErrHandle:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Call gErrhandler.LogError(MODULE_NAME, "cmdToFile_Click")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub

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

Private Sub SelectFile()
On Error GoTo ErrHandle
Dim PathName As String

   cmdDialog.filename = ""
   cmdDialog.DialogTitle = "ระบุชื่อ File"
   cmdDialog.InitDir = gAppPathReport
   cmdDialog.DefaultExt = "csv"
   cmdDialog.Flags = cdlOFNOverwritePrompt
   cmdDialog.Filter = FilterPic
   cmdDialog.FilterIndex = 1
   cmdDialog.ShowSave
   PathName = cmdDialog.filename
   
   If PathName = "" Then
      txtToFile.Text = ""
      chkToFile.value = Unchecked
      cmdToFile.Enabled = False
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
   Call InitForm_Style(Me, True, True, True)

   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   
   Set mGridEX = New CGridEX
   Set mArray = New CgrdArray
   Call InitGrid
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
      mskDoh_no.Mask = gConstMachineMask9
   Else ' นอกเงินทุน
      mskDoh_no.Mask = gConstMachineMask8
   End If
   With cmdDate
      .Item(0).Picture = LoadResPicture("CALENDAR", 0)
      .Item(1).Picture = LoadResPicture("CALENDAR", 0)
   End With
   
   cmdPrint.Enabled = False
   cmdToFile.Enabled = False
   txtToFile.Locked = True
   chkToFile.value = False
   Frame3.Enabled = False
   
   txtFromRentGroupCode.Enabled = False
   cmdFromRentGroupCode.Enabled = False
   txtToRentGroupCode.Enabled = False
   cmdToRentGroupCode.Enabled = False
   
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
   Set mGridEX = Nothing
   Set mArray = Nothing
   Set frmEMSS219 = Nothing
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
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   mArray.Clear
   mGridEX.Rebind
   cmdPrint.Enabled = False
   chkToFile.value = False
   Frame3.Enabled = False
   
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
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SetHighLightMaskEdBox(mskDate(Index))
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub mskDoh_no_Change()
On Error GoTo ErrHandle

   mArray.Clear
   mGridEX.Rebind
   mDOH_ID = ""
   cmdPrint.Enabled = False
   chkToFile.value = False
   Frame3.Enabled = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDoh_no_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub mskDoh_no_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(mskDoh_no)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDoh_no_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub mskDoh_no_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
Dim sOrg_name As String
Dim sOrg_ID As String

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If mskDoh_no.Text = gConstOrgFormat Then GoTo BEFORE_EXIT
   If KeyCode = 13 Then
      If Not GetDataintomskDoh_no Then GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDoh_no_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

   Call Grid_Init_Default(GridDetail, False, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ขอเลิกเช่า", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่สิ้นสุดการเช่า", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ขอเช่า", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ขอเช่า", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สาเหตุการเลิกเช่า", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ระยะเวลาให้เช่า", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 3, jgexAlignCenter)
   m_TotalWidth = 33
      
   Call CrateGrid(GridDetail, m_GXColumns, m_TotalWidth)
   
   Call mArray.init(CONST_COL_COUNT)

   Call mGridEX.InitObject(GridDetail, mArray, , False)
   
    GridDetail.Columns(1).Width = 2325
    GridDetail.Columns(2).Width = 2385
    GridDetail.Columns(3).Width = 1700
    GridDetail.Columns(4).Width = 2325
    GridDetail.Columns(5).Width = 1700
    GridDetail.Columns(6).Width = 2385
    GridDetail.Columns(7).Width = 1470
    GridDetail.Columns(8).Width = 1185

   mGridEX.AutoSortColumn = False
   mGridEX.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim sData As String
   Dim pData() As String, pDataReturn() As String
   Dim i As Long, lngRowCount As Long, lngColCount As Long
   Dim blnFlagOverLimitRows As Boolean, bEOF As Boolean
   Dim cls As clsPipeData

   LoadData = False
   mArray.Clear
   mGridEX.Rebind
   
   pSASD = gSASc.SASDAlloc

   If Not AddVarData(pSASD) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, "E2_SrhCancelRent", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   sData = gSASc.SASDGetValue(rcode, "RET_CODE")
   If val(sData) = RET_OVER_MAX_LIMIT_ROW Then  ' มีข้อมูลเกิน limit ที่ตั้งไว้
      blnFlagOverLimitRows = True
   ElseIf Not SASDShow_Return_Get(gSASc, rcode) Then
      GoTo BEFORE_EXIT
   End If

   'Output Data
   sData = gSASc.SASDGetValue(rcode, "ROW_COUNT")
   lngRowCount = val(sData)

   lngRowCount = SASDGetValue(gSASc, rcode, row_count)
   lngColCount = SASDGetValue(gSASc, rcode, COL_COUNT)
   ReDim pDataReturn(lngColCount - 1) As String
   ReDim pData(CONST_COL_COUNT - 1) As String

    If lngRowCount < 1 Then GoTo BEFORE_EXIT

   Set cls = New clsPipeData
   If Not cls.init(gSASc, ColumnPipe, lngRowCount, CONST_COL_COUNT, rcode) Then GoTo BEFORE_EXIT
   
   Call cls.SetValue(CONST_C_DOC_NO, "C_DOC_NO")
   'Call cls.SetValue(CONST_CANCEL_DATE, "CANCEL_DATE")
   
   Call cls.SetValue(CONST_R_DOC_NO, "R_DOC_NO")
   Call cls.SetValue(CONST_CON_EFF_DATE, "CON_EFF_DATE")
   Call cls.SetValue(CONST_CON_END_DATE, "CON_END_DATE")
   Call cls.SetValue(CONST_CON_EXP_DATE, "CON_EXP_DATE")
   Call cls.SetValue(CONST_RENT_TIME, "RENT_TIME")
   Call cls.SetValue(CONST_FLAG_APPR, "FLAG_APPR")
   Call cls.SetValue(CONST_RENT_TYPE_CODE, "RENT_TYPE_CODE")
   Call cls.SetValue(CONST_DOH_NO, "DOH_NO ")
   Call cls.SetValue(CONST_CANCEL_CAUSE, "CANCEL_CAUSE ")

   Dim pCDocNo As String
   Dim pCancelDate As String
   Dim pRDocNo As String
   Dim pConEffDate As String
   Dim pConExpDate As String
   Dim pRentTime As String
   Dim pSumRent As String
   Dim pFlagAppr As String
   Dim pEndDate As String
   Dim pRentTypeCode As String
   Dim pDohNo As String
   Dim pCancelCause As String

   For i = 0 To lngRowCount - 1
      'Call GetData_Record_Array(gSASc, rcode, pDataReturn, i)
      pCDocNo = cls.GetValue(CONST_C_DOC_NO)
      'pCancelDate = cls.GetValue(CONST_CANCEL_DATE)
      pRDocNo = cls.GetValue(CONST_R_DOC_NO)
      pConEffDate = cls.GetValue(CONST_CON_EFF_DATE)
      pConExpDate = cls.GetValue(CONST_CON_EXP_DATE)
      pEndDate = cls.GetValue(CONST_CON_END_DATE)
      pRentTime = cls.GetValue(CONST_RENT_TIME)
      pFlagAppr = cls.GetValue(CONST_FLAG_APPR)
      pRentTypeCode = cls.GetValue(CONST_RENT_TYPE_CODE)
      pDohNo = cls.GetValue(CONST_DOH_NO)
      pCancelCause = cls.GetValue(CONST_CANCEL_CAUSE)

      pData(CONST_C_DOC_NO) = pCDocNo
      'pData(CONST_CANCEL_DATE) = UserDateToThai(pCancelDate) 'วันที่เลิกเช่า
      pData(CONST_R_DOC_NO) = pRDocNo
      pData(CONST_CON_EFF_DATE) = UserDateToThai(pConEffDate)
      pData(CONST_CON_EXP_DATE) = UserDateToThai(pConExpDate)
      pData(CONST_CON_END_DATE) = ThaiDate(pEndDate)
      pRentTime = GetRentTime(pRentTypeCode, pRentTime, pConEffDate, pEndDate)
      If pRentTime = "" Then
         pData(CONST_RENT_TIME) = ""
         pData(CONST_CON_END_DATE) = "เลิกเช่าก่อนเริ่มสัญญา"
      Else
         pData(CONST_RENT_TIME) = pRentTime
      End If
      'pData(CONST_FLAG_APPR) = pFlagAppr
      If pFlagAppr = F_APPR_YES Then
         pData(CONST_FLAG_APPR) = N_APPR_YES
      ElseIf Trim$(pDataReturn(7)) = N_APPR_YES Then
         pData(CONST_FLAG_APPR) = N_APPR_NO
      Else
         pData(CONST_FLAG_APPR) = N_APPR_O
      End If

      pData(CONST_DOH_NO) = Format_Machine(pDohNo)
      pData(CONST_CANCEL_CAUSE) = pCancelCause
      
      mArray.Add pData
   Next i

   mGridEX.Rebind
   
   If blnFlagOverLimitRows Then
      Call GetResMsg(0, GetMsg(Over_Limit_Data_Return, "[" & lngRowCount & " Records]" & vbNewLine), , vbInformation, MSG_TITLE_INFORMATION)
   End If
   
   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function
Private Function AddVarData(ByVal pSASD As Long) As Boolean
On Error GoTo ErrHandle
 
   Dim pDohID As String
   Dim pDohNo As String
   Dim pEndDateFrom As String
   Dim pEndDateTo As String
   Dim pBudgetEquipType As String
   Dim pMfgYear As String
   Dim pEqTypeCodeFrom As String
   Dim pEqTypeCodeTo As String
   Dim pRentGroupCodeFrom As String
   Dim pRentGroupCodeTo As String
   Dim pRentOrgCodeFrom As String
   Dim pRentOrgCodeTo As String
 
   Dim sOWNER_ORG_CODE As String
   Dim pformat As String

   AddVarData = False
   
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then  'ในเงินทุน
      pformat = gConstMachineFormat9
   Else 'นอกเงินทุน
      pformat = gConstMachineFormat8
   End If
   
   pDohID = ""
   pDohNo = ""
   pEndDateFrom = ""
   pEndDateTo = ""
   pBudgetEquipType = ""
   pMfgYear = ""
   pEqTypeCodeFrom = ""
   pEqTypeCodeTo = ""
   pRentGroupCodeFrom = ""
   pRentGroupCodeTo = ""
   pRentOrgCodeFrom = ""
   pRentOrgCodeTo = ""
   
   If Trim$(mskDoh_no.Text) <> pformat Then pDohID = Trim$(mDOH_ID)
   
   If mskDate(0).Text <> gConstMskDate Then pEndDateFrom = DateDMY2YMD(Trim$(mskDate(0).Text))
   If mskDate(1).Text <> gConstMskDate Then pEndDateTo = DateDMY2YMD(Trim$(mskDate(1).Text))
   If mskDate(1).Text = gConstMskDate And mskDate(0).Text <> gConstMskDate Then pEndDateTo = DateDMY2YMD(Trim$(mskDate(0).Text))

   If Trim$(mDohNo) <> "" Then pDohNo = mDohNo
   If Trim$(txtMfgYear.Text) <> "" Then pMfgYear = Trim$(txtMfgYear.Text)
   If Trim$(txtFromEqTypeCode.Text) <> "" Then pEqTypeCodeFrom = Trim$(txtFromEqTypeCode.Text)
   If Trim$(txtToEqTypeCode.Text) <> "" Then pEqTypeCodeTo = Trim$(txtToEqTypeCode.Text)
  ' If Trim$(mBudgetEquipType) <> "" Then pBudgetEquipType = gCurrBudgetEquipType
   If Trim$(txtFromRentGroupCode.Text) <> "" Then pRentGroupCodeFrom = Trim$(txtFromRentGroupCode.Text)
   If Trim$(txtToRentGroupCode.Text) <> "" Then pRentGroupCodeTo = Trim$(txtToRentGroupCode.Text)
   If Trim$(mRentOrgCodeFrom) <> "" Then pRentOrgCodeFrom = mRentOrgCodeFrom
   If Trim$(mRentOrgCodeTo) <> "" Then pRentOrgCodeTo = mRentOrgCodeTo
   
   
   If Trim$(txtFromEqTypeCode.Text) = "" And Trim$(txtToEqTypeCode.Text) <> "" Then
      pEqTypeCodeFrom = Trim$(txtToEqTypeCode.Text)
      txtFromEqTypeCode.Text = pEqTypeCodeFrom
      txtFromEqTypeName.Text = Trim$(txtToEqTypeName.Text)
   End If
   
   If Trim$(txtFromRentGroupCode.Text) = "" And Trim$(txtToRentGroupCode.Text) <> "" Then
      pRentGroupCodeFrom = Trim$(txtToRentGroupCode.Text)
      txtFromRentGroupCode.Text = pRentGroupCodeFrom
      txtFromRentGroupName.Text = Trim$(txtToRentGroupName.Text)
   End If
   
   
   
   pBudgetEquipType = gCurrBudgetEquipType

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   
' ********************** Add Data *********************
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   
   If Trim$(pDohID) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "DOH_ID", pDohID) Then GoTo BEFORE_EXIT
   End If
   
   If Trim$(pDohNo) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "DOH_NO", pDohNo) Then GoTo BEFORE_EXIT
   End If
   
   If Trim$(pEndDateFrom) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "END_DATE_FROM", pEndDateFrom) Then GoTo BEFORE_EXIT
   End If
   
   If Trim$(pEndDateTo) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "END_DATE_TO", pEndDateTo) Then GoTo BEFORE_EXIT
   End If
   
   If pMfgYear <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "MFG_YEAR", pMfgYear) Then GoTo BEFORE_EXIT
   End If
   
   If pEqTypeCodeFrom <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE_FR", pEqTypeCodeFrom) Then GoTo BEFORE_EXIT
   End If
   
   If pEqTypeCodeTo <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE_TO", pEqTypeCodeTo) Then GoTo BEFORE_EXIT
   End If
   
   If pRentGroupCodeFrom <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "RENT_GROUP_CODE_FR", pRentGroupCodeFrom) Then GoTo BEFORE_EXIT
   End If
   
   If pRentGroupCodeTo <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "RENT_GROUP_CODE_TO", pRentGroupCodeTo) Then GoTo BEFORE_EXIT
   End If
   
   If pRentOrgCodeFrom <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "RENT_ORG_CODE_FROM", pRentOrgCodeFrom) Then GoTo BEFORE_EXIT
   End If
   
   If pRentOrgCodeTo <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "RENT_ORG_CODE_TO", pRentOrgCodeTo) Then GoTo BEFORE_EXIT
   End If
   
'   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
'   If Not SASDAddVar(gSASc, pSASD, "ORG_LEVEL", gUser.Org_Level) Then GoTo BEFORE_EXIT
'   If Not SASDAddVar(gSASc, pSASD, "ORG_CENTER", gUser.Org_Center) Then GoTo BEFORE_EXIT
'   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT

   AddVarData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVarData")
   Err.Raise gErrhandler.LastErrNo, "AddVarData", gErrhandler.LastErrMsg
End Function
Private Function Validate_Data() As Boolean
On Error GoTo ErrHandle
Dim sOrg_name As String
Dim sOrg_ID As String
Dim i As Long
Dim sFormat As String

   Validate_Data = False

   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then  'ในเงินทุน
      sFormat = gConstMachineFormat9
   Else 'นอกเงินทุน
      sFormat = gConstMachineFormat8
   End If
      
Dim ToRentTemp As String
   
   ToRentTemp = ""
 
'############ BACK UP RENTGROUP CODE & COPY EQTYPECODE #############
  
   If Trim$(txtToEqTypeCode.Text) = "" Then
      If Trim$(txtToRentGroupCode.Text) <> "" Then
         ToRentTemp = Trim$(txtToRentGroupCode.Text)
      End If
      txtToEqTypeCode.Text = Trim$(txtFromEqTypeCode.Text)
   End If

'################ PASTH RENTGROUP IF BACKUP AVAIVAL ################

   If Trim$(txtToRentGroupCode.Text) = "" Then
      If ToRentTemp <> "" Then
         txtToRentGroupCode.Text = ToRentTemp
      Else
         txtToRentGroupCode.Text = Trim$(txtFromRentGroupCode.Text)
      End If
   End If

'################## END OF TRANSPORTATION DATA #####################

   If mskDate(0).Text = gConstMskDate And mskDate(1).Text = gConstMskDate _
      And Trim$(mskDoh_no.Text) = sFormat And Trim$(txtFromEqTypeCode.Text) = "" _
      And Trim$(txtToEqTypeCode.Text) = "" _
      And Trim$(txtFromRentGroupCode.Text) = "" _
      And Trim$(txtToRentGroupCode.Text) = "" _
      And Trim$(txtMfgYear.Text) = "" Then
      Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If mskDoh_no.Enabled Then mskDoh_no.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(mskDoh_no.Text) <> sFormat Then
      If Not GetDataintomskDoh_no Then GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(0).Text, False, , "วันที่สิ้นสุดการเช่าจาก", , False) Then
      mLock.UnlockUI: If mskDate(0).Enabled Then mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not Validate_Date(mskDate(1).Text, False, , "วันที่สิ้นสุดการเช่าถึง", , False) Then
      mLock.UnlockUI: If mskDate(1).Enabled Then mskDate(1).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not CheckDateFromTo(mskDate(0).Text, mskDate(1), "วันที่สิ้นสุดการเช่าจาก", "วันที่สิ้นสุดการเช่าถึง") Then
      mLock.UnlockUI: If mskDate(0).Enabled Then mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   
   '-------------EQ_TYPE------------

   If Trim$(txtFromEqTypeCode.Text) = "" And Trim$(txtToEqTypeCode.Text) <> "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblFromEqType.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtFromEqTypeCode.Enabled Then txtFromEqTypeCode.SetFocus
      GoTo BEFORE_EXIT
   ElseIf Trim$(txtFromEqTypeCode.Text) <> "" Then
      If Not ValidateEqTypeCode(CONST_MODE_EQ_TYPE_CODE_1) Then GoTo BEFORE_EXIT
      If Trim$(txtToEqTypeCode.Text) <> "" Then
         If Not ValidateEqTypeCode(CONST_MODE_EQ_TYPE_CODE_2) Then GoTo BEFORE_EXIT
      End If
   End If
   
   '-------------RENT_GROUP------------
   
   If Trim$(txtFromRentGroupCode.Text) = "" And Trim$(txtToRentGroupCode.Text) <> "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblFromRentGroup.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtFromRentGroupCode.Enabled Then txtFromRentGroupCode.SetFocus
      GoTo BEFORE_EXIT
   ElseIf Trim$(txtFromRentGroupCode.Text) <> "" Then
      If Not ValidateRentGroup(CONST_MODE_RENT_GROUP_CODE_1) Then GoTo BEFORE_EXIT
      If Trim$(txtToRentGroupCode.Text) <> "" Then
         If Not ValidateRentGroup(CONST_MODE_RENT_GROUP_CODE_2) Then GoTo BEFORE_EXIT
      End If
   End If
   
   If Not CheckPartTypeFromTo(txtFromEqTypeCode.Text, txtToEqTypeCode.Text, "รหัสเครื่องจักรกลจาก", "รหัสเครื่องจักรกลถึง") Then
      mLock.UnlockUI
      If txtFromEqTypeCode.Enabled Then txtFromEqTypeCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not CheckPartTypeFromTo(txtFromRentGroupCode.Text, txtToRentGroupCode.Text, "กลุ่มเครื่องจักรกลจาก", "กลุ่มเครื่องจักรกลถึง") Then
      mLock.UnlockUI
      If txtFromRentGroupCode.Enabled Then txtFromRentGroupCode.SetFocus
      GoTo BEFORE_EXIT
   End If

   
   
   If chkToFile.value Then
      If Trim$(txtToFile.Text) <> "" Then
         If Not Check_PathFile(Trim$(txtToFile.Text)) Then GoTo BEFORE_EXIT
      End If
   End If

   
   Validate_Data = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Data")
   Err.Raise gErrhandler.LastErrNo, "Validate_Data", gErrhandler.LastErrMsg
End Function
Private Function ValidateData_Doh() As Boolean
On Error GoTo ErrHandle

   ValidateData_Doh = False
   
   If Not Validate_MskMachine(mskDoh_no, True, Label11.Caption) Then
      mLock.UnlockUI: If mskDoh_no.Enabled Then mskDoh_no.SetFocus
      GoTo BEFORE_EXIT
   End If
      
   ValidateData_Doh = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData_Doh")
   Err.Raise gErrhandler.LastErrNo, "ValidateData_Doh", gErrhandler.LastErrMsg
End Function
Private Function GetDataintomskDoh_no() As Boolean
On Error GoTo ErrHandle
Dim sFormat As String
Dim sDOH_ID As String

   GetDataintomskDoh_no = False
   
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then  'ในเงินทุน
      sFormat = gConstMachineFormat9
   Else 'นอกเงินทุน
      sFormat = gConstMachineFormat8
   End If
   
   If mskDoh_no.Text = sFormat Then
      mLock.UnlockUI: If mskDoh_no.Enabled Then mskDoh_no.SetFocus
      GoTo BEFORE_EXIT
   End If
    
   If Not ValidateData_Doh Then GoTo BEFORE_EXIT
   If Not LoadDataMskDoh_id(mskDoh_no, Label11.Caption, sDOH_ID) Then
      mLock.UnlockUI: If mskDoh_no.Enabled Then mskDoh_no.SetFocus
      GoTo BEFORE_EXIT
   End If
   mDOH_ID = Trim$(sDOH_ID)

   GetDataintomskDoh_no = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetDataintomskDoh_no")
   Err.Raise gErrhandler.LastErrNo, "GetDataintomskDoh_no", gErrhandler.LastErrMsg
End Function



Private Sub txtFromEqTypeCode_Change()
On Error GoTo ErrHandle

   mArray.Clear
   mGridEX.Rebind
   txtFromEqTypeName.Text = ""
   txtFromRentGroupCode.Text = ""
   txtFromRentGroupName.Text = ""
   txtToRentGroupCode.Text = ""
   txtToRentGroupName.Text = ""
   
   cmdPrint.Enabled = False
   chkToFile.value = False
   Frame3.Enabled = False
   If Trim$(txtFromEqTypeCode.Text) <> "" And Trim$(txtFromEqTypeCode.Text) = Trim$(txtToEqTypeCode.Text) Then
      Call validateTextBoxRenderGroup(False)
   Else
      Call validateTextBoxRenderGroup(True)
   End If

   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtFromEqTypeCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub validateTextBoxRenderGroup(ByVal sFlagRender As Boolean)
On Error GoTo ErrHandle
'   If Not mLock.LockUI Then
'      Exit Sub
'   End If
   
   If sFlagRender Then
      If Trim$(txtFromEqTypeCode.Text) <> "" And Trim$(txtToEqTypeCode.Text) <> "" Then
         txtFromRentGroupCode.Text = ""
         txtFromRentGroupName.Text = ""
         txtToRentGroupCode.Text = ""
         txtToRentGroupName.Text = ""
         txtFromRentGroupCode.Enabled = False
         cmdFromRentGroupCode.Enabled = False
         txtToRentGroupCode.Enabled = False
         cmdToRentGroupCode.Enabled = False
      Else
         txtFromRentGroupCode.Enabled = True
         cmdFromRentGroupCode.Enabled = True
         txtToRentGroupCode.Enabled = True
         cmdToRentGroupCode.Enabled = True
      End If
      If Trim$(txtFromEqTypeCode.Text) = "" Then
         txtFromRentGroupCode.Enabled = False
         cmdFromRentGroupCode.Enabled = False
         txtToRentGroupCode.Enabled = False
         cmdToRentGroupCode.Enabled = False
      End If
   Else
      txtFromRentGroupCode.Enabled = True
      cmdFromRentGroupCode.Enabled = True
      txtToRentGroupCode.Enabled = True
      cmdToRentGroupCode.Enabled = True
   End If
   
BEFORE_EXIT:
'   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "validateTextBoxRenderGroup")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtFromEqTypeCode_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtFromEqTypeCode)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtFromEqTypeCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtFromEqTypeCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If KeyCode = 13 Then
      If Trim$(txtFromEqTypeCode.Text) = "" Then GoTo BEFORE_EXIT
      If Not ValidateEqTypeCode(CONST_MODE_EQ_TYPE_CODE_1) Then GoTo BEFORE_EXIT
      
      If Trim$(txtFromEqTypeCode.Text) <> "" And Trim$(txtFromEqTypeCode.Text) = Trim$(txtToEqTypeCode.Text) Then
         Call validateTextBoxRenderGroup(False)
      Else
         Call validateTextBoxRenderGroup(True)
      End If
      
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtFromEqTypeCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMfgYear_Change()
On Error GoTo ErrHandle

   mArray.Clear
   mGridEX.Rebind
   
   cmdPrint.Enabled = False
   chkToFile.value = False
   Frame3.Enabled = False
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMfgYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub

Private Sub txtToEqTypeCode_Change()
On Error GoTo ErrHandle
   
   mArray.Clear
   mGridEX.Rebind
   txtToEqTypeName.Text = ""
   txtToRentGroupCode.Text = ""
   txtToRentGroupName.Text = ""
   
   cmdPrint.Enabled = False
   chkToFile.value = False
   Frame3.Enabled = False
   If Trim$(txtToEqTypeCode.Text) <> "" Then
      If Trim$(txtFromEqTypeCode.Text) = Trim$(txtToEqTypeCode.Text) Then
         Call validateTextBoxRenderGroup(False)
      Else
         Call validateTextBoxRenderGroup(True)
      End If
   Else
      Call validateTextBoxRenderGroup(True)
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtToEqTypeCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtToEqTypeCode_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtToEqTypeCode)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtToEqTypeCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtToEqTypeCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If KeyCode = 13 Then
      If Trim$(txtToEqTypeCode.Text) = "" Then GoTo BEFORE_EXIT
      If Not ValidateEqTypeCode(CONST_MODE_EQ_TYPE_CODE_2) Then GoTo BEFORE_EXIT
      If Trim$(txtToEqTypeCode.Text) <> "" Then
         If Trim$(txtFromEqTypeCode.Text) = Trim$(txtToEqTypeCode.Text) Then
            Call validateTextBoxRenderGroup(False)
         Else
            Call validateTextBoxRenderGroup(True)
         End If
      Else
         Call validateTextBoxRenderGroup(True)
      End If
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtToEqTypeCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub txtFromRentGroupCode_Change()
On Error GoTo ErrHandle

   mArray.Clear
   mGridEX.Rebind
   txtFromRentGroupName.Text = ""
   
   cmdPrint.Enabled = False
   chkToFile.value = False
   Frame3.Enabled = False
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtFromRentGroupCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtFromRentGroupCode_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtFromRentGroupCode)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtFromRentGroupCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtFromRentGroupCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Trim$(txtFromRentGroupCode.Text) = "" Then GoTo BEFORE_EXIT
   'If iMode.Mode = Add Or iMode.Mode = edit Then GoTo BEFORE_EXIT
   If KeyCode = 13 Then
      If Not ValidateEqTypeCode(CONST_MODE_EQ_TYPE_CODE_1) Then Call ClearField_NonClear_EqTypeCode(CONST_MODE_EQ_TYPE_CODE_1):   GoTo BEFORE_EXIT
      If Not CheckKeyDown_Permission(cmdFromRentGroupCode.tag, KeyCode) Then GoTo BEFORE_EXIT
      If Not ValidateRentGroup(CONST_MODE_RENT_GROUP_CODE_1) Then Call ClearField_NonClear_Rentgroup(CONST_MODE_RENT_GROUP_CODE_1):    GoTo BEFORE_EXIT
      'iMode.Mode = Ready
      'Call SetButton(iMode.Mode)
      'Call SetMode(Me, iMode.Mode)
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtFromRentGroupCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub





Private Sub txtToRentGroupCode_Change()
On Error GoTo ErrHandle

   mArray.Clear
   mGridEX.Rebind
   txtToRentGroupName.Text = ""
   
   cmdPrint.Enabled = False
   chkToFile.value = False
   Frame3.Enabled = False
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtToRentGroupCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtToRentGroupCode_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtToRentGroupCode)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtToRentGroupCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtToRentGroupCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Trim$(txtToRentGroupCode.Text) = "" Then GoTo BEFORE_EXIT

   If KeyCode = 13 Then
      If Not ValidateEqTypeCode(CONST_MODE_EQ_TYPE_CODE_1) Then GoTo BEFORE_EXIT
      If Not ValidateRentGroup(CONST_MODE_RENT_GROUP_CODE_3) Then GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtFromRentGroupCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateEqTypeCode(ByVal pMode As String) As Boolean
On Error GoTo ErrHandle

   ValidateEqTypeCode = False

   If pMode = CONST_MODE_EQ_TYPE_CODE_1 Then

      If txtFromEqTypeCode.Locked = True Then ValidateEqTypeCode = True: GoTo BEFORE_EXIT
   
      If Trim$(txtFromEqTypeCode.Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblFromEqType.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtFromEqTypeCode.Enabled Then txtFromEqTypeCode.SetFocus
         GoTo BEFORE_EXIT
      End If

      If Not IsNumeric(txtFromEqTypeCode.Text) Or Len(Trim$(txtFromEqTypeCode.Text)) < 2 Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblFromEqType.Caption, , "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtFromEqTypeCode.Enabled Then txtFromEqTypeCode.SetFocus
         GoTo BEFORE_EXIT
      End If

      If Not LoadDataEqTypeCode(CONST_MODE_EQ_TYPE_CODE_1) Then
         mLock.UnlockUI
         If txtFromEqTypeCode.Enabled Then txtFromEqTypeCode.SetFocus
         GoTo BEFORE_EXIT
      End If
   
   ElseIf pMode = CONST_MODE_EQ_TYPE_CODE_2 Then
      If txtToEqTypeCode.Locked = True Then ValidateEqTypeCode = True: GoTo BEFORE_EXIT
   
      If Trim$(txtToEqTypeCode.Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblToEqType.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtToEqTypeCode.Enabled Then txtToEqTypeCode.SetFocus
         GoTo BEFORE_EXIT
      End If

      If Not IsNumeric(txtToEqTypeCode.Text) Or Len(Trim$(txtToEqTypeCode.Text)) < 2 Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblToEqType.Caption, , "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtToEqTypeCode.Enabled Then txtToEqTypeCode.SetFocus
         GoTo BEFORE_EXIT
      End If

      If Not LoadDataEqTypeCode(CONST_MODE_EQ_TYPE_CODE_2) Then
         mLock.UnlockUI
         If txtToEqTypeCode.Enabled Then txtToEqTypeCode.SetFocus
         GoTo BEFORE_EXIT
      End If
   
   End If
   
   ValidateEqTypeCode = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateEqTypeCode")
   Err.Raise gErrhandler.LastErrNo, "ValidateEqTypeCode", gErrhandler.LastErrMsg
End Function

Private Function LoadDataEqTypeCode(ByVal pMode As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim sChek As String
Dim sID As String
Dim sType As String

   LoadDataEqTypeCode = False
   
   If pMode = CONST_MODE_EQ_TYPE_CODE_1 Then
      sID = Trim$(txtFromEqTypeCode.Text)
   ElseIf pMode = CONST_MODE_EQ_TYPE_CODE_2 Then
      sID = Trim$(txtToEqTypeCode.Text)
   End If
   
   pSASD = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   'input Data
   If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE", sID) Then GoTo BEFORE_EXIT
   'If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSASc, "E1_GetEquipType", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
   If Not SASDShow_Return_Get(gSASc, rcode, , , , lblFromEqType.Caption) Then GoTo BEFORE_EXIT
   
   'Output Data
   If pMode = CONST_MODE_EQ_TYPE_CODE_1 Then
      txtFromEqTypeName.Text = gSASc.SASDGetValue(rcode, "EQ_TYPE_NAME")
   ElseIf pMode = CONST_MODE_EQ_TYPE_CODE_2 Then
      txtToEqTypeName.Text = gSASc.SASDGetValue(rcode, "EQ_TYPE_NAME")
   End If
   
   LoadDataEqTypeCode = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataEqTypeCode")
   Err.Raise gErrhandler.LastErrNo, "LoadDataEqTypeCode", gErrhandler.LastErrMsg
End Function

Private Sub cmdFromEqTypeCode_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim frm As frmEMSS129
   Set frm = New frmEMSS129
   Load frm
   If Not frm.LoadFormCancel Then
      frm.show vbModal
      If Not frm.SelectCancel Then
         txtFromEqTypeCode.Text = frm.gId
         txtFromEqTypeName.Text = frm.gDesc
         txtFromRentGroupCode.Text = ""
         txtFromRentGroupName.Text = ""
         
         If Trim$(txtFromEqTypeCode.Text) <> "" And Trim$(txtFromEqTypeCode.Text) = Trim$(txtToEqTypeCode.Text) Then
            Call validateTextBoxRenderGroup(False)
         Else
            Call validateTextBoxRenderGroup(True)
         End If

         
      End If
   End If
   mLock.UnlockUI: If txtFromEqTypeCode.Enabled Then txtFromEqTypeCode.SetFocus
   
   Unload frm

BEFORE_EXIT:
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not mClsReport Is Nothing Then Set mClsReport = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not mClsReport Is Nothing Then Set mClsReport = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFromEqTypeCode_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdToEqTypeCode_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim frm As frmEMSS129
   Set frm = New frmEMSS129
   Load frm
   If Not frm.LoadFormCancel Then
      frm.show vbModal
      If Not frm.SelectCancel Then
         txtToEqTypeCode.Text = frm.gId
         txtToEqTypeName.Text = frm.gDesc
         txtToRentGroupCode.Text = ""
         txtToRentGroupName.Text = ""
         If Trim$(txtToEqTypeCode.Text) <> "" Then
            If Trim$(txtFromEqTypeCode.Text) = Trim$(txtToEqTypeCode.Text) Then
               Call validateTextBoxRenderGroup(False)
            Else
               Call validateTextBoxRenderGroup(True)
            End If
         Else
            Call validateTextBoxRenderGroup(True)
         End If
      End If
   End If
   mLock.UnlockUI: If txtToEqTypeCode.Enabled Then txtToEqTypeCode.SetFocus
   
   Unload frm

BEFORE_EXIT:
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not mClsReport Is Nothing Then Set mClsReport = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not mClsReport Is Nothing Then Set mClsReport = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdToEqTypeCode_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateRentGroup(ByVal pMode As String) As Boolean
On Error GoTo ErrHandle

   ValidateRentGroup = False
   
   If pMode = CONST_MODE_RENT_GROUP_CODE_1 Or pMode = CONST_MODE_RENT_GROUP_CODE_3 Then
   
   If Trim$(txtFromRentGroupCode.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblFromRentGroup.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtFromRentGroupCode.Enabled Then txtFromRentGroupCode.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not IsNumeric(txtFromRentGroupCode.Text) Or Len(Trim$(txtFromRentGroupCode.Text)) < 2 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblFromRentGroup.Caption, , "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtFromRentGroupCode.Enabled Then txtFromRentGroupCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   

   ElseIf pMode = CONST_MODE_RENT_GROUP_CODE_2 Then
   
      If Trim$(txtToRentGroupCode.Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblToRentGroup.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtToRentGroupCode.Enabled Then txtToRentGroupCode.SetFocus
         GoTo BEFORE_EXIT
      End If

      If Not IsNumeric(txtToRentGroupCode.Text) Or Len(Trim$(txtToRentGroupCode.Text)) < 2 Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblToRentGroup.Caption, , "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtToRentGroupCode.Enabled Then txtToRentGroupCode.SetFocus
         GoTo BEFORE_EXIT
      End If

   End If

   If Not LoadDataRentGroup(pMode) Then GoTo BEFORE_EXIT

   ValidateRentGroup = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateRentGroup")
   Err.Raise gErrhandler.LastErrNo, "ValidateRentGroup", gErrhandler.LastErrMsg
End Function

Private Function LoadDataRentGroup(ByVal pMode As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim sEqTypeCode As String
Dim sRentGroupCode As String
Dim sStatus As String
Dim sOk As String
Dim lngRowCount As Long, lngColCount As Long

Dim i As Long

   LoadDataRentGroup = False

   If pMode = CONST_MODE_RENT_GROUP_CODE_1 Then
      sEqTypeCode = Trim$(txtFromEqTypeCode.Text)
      sRentGroupCode = Trim$(txtFromRentGroupCode.Text)
   ElseIf pMode = CONST_MODE_RENT_GROUP_CODE_2 Then
      sEqTypeCode = Trim$(txtToEqTypeCode.Text)
      sRentGroupCode = Trim$(txtToRentGroupCode.Text)
   ElseIf pMode = CONST_MODE_RENT_GROUP_CODE_3 Then
      sEqTypeCode = Trim$(txtFromEqTypeCode.Text)
      sRentGroupCode = Trim$(txtToRentGroupCode.Text)
   End If

   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE", sEqTypeCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RENT_GROUP_CODE", sRentGroupCode) Then GoTo BEFORE_EXIT
   
   'Call Service
   If Not CallService(gSASc, "E2_GetRentGroup", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

'  Check data
   If Not SASDShow_Return_Get(gSASc, rcode, , , , lblFromRentGroup.Caption) Then GoTo BEFORE_EXIT

   'Output Data

   If pMode = CONST_MODE_RENT_GROUP_CODE_1 Then
      txtFromRentGroupName.Text = gSASc.SASDGetValue(rcode, "RENT_GROUP_NAME")
   ElseIf pMode = CONST_MODE_RENT_GROUP_CODE_2 Or pMode = CONST_MODE_RENT_GROUP_CODE_3 Then
      txtToRentGroupName.Text = gSASc.SASDGetValue(rcode, "RENT_GROUP_NAME")
   End If
   
   LoadDataRentGroup = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataRentGroup")
   Err.Raise gErrhandler.LastErrNo, "LoadDataRentGroup", gErrhandler.LastErrMsg
End Function


Private Sub ClearField_NonClear_EqTypeCode(ByVal pMode As String)
On Error GoTo ErrHandle
Dim obj As control

'   If pMode = CONST_MODE_EQ_TYPE_CODE_1 Then
'
'      For Each obj In Me
'         If (TypeOf obj Is SmartTextBox) Then
'            If obj.Name <> txtFromEqTypeCode.Name Then
'               obj.Text = ""
'            End If
'         End If
'         If (TypeOf obj Is ComboBox) Then
'            obj.listindex = -1
'            obj.Text = ""
'         End If
'         If (TypeOf obj Is CheckBox) Then
'            obj.value = False
'         End If
'      Next obj
'      If Not mFromLoad Then mLock.UnlockUI: If txtFromEqTypeCode.enabled Then txtFromEqTypeCode.SetFocus
'
'   ElseIf pMode = CONST_MODE_EQ_TYPE_CODE_2 Then
'      For Each obj In Me
'         If (TypeOf obj Is SmartTextBox) Then
'            If obj.Name <> txtToEqTypeCode.Name Then
'               obj.Text = ""
'            End If
'         End If
'         If (TypeOf obj Is ComboBox) Then
'            obj.listindex = -1
'            obj.Text = ""
'         End If
'         If (TypeOf obj Is CheckBox) Then
'            obj.value = False
'         End If
'      Next obj
'      If Not mFromLoad Then mLock.UnlockUI: If txtToEqTypeCode.enabled Then txtToEqTypeCode.SetFocus
'
'   End If


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField_NonClear_EqTypeCode")
   Err.Raise gErrhandler.LastErrNo, "ClearField_NonClear_EqTypeCode", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField_NonClear_Rentgroup(ByVal pMode As String)
On Error GoTo ErrHandle
Dim obj As control

   If pMode = CONST_MODE_RENT_GROUP_CODE_1 Then
      For Each obj In Me
         If (TypeOf obj Is SmartTextBox) Then
            If obj.Name <> txtFromEqTypeCode.Name Then
               If obj.Name <> txtFromEqTypeName.Name Then
                  If obj.Name <> txtFromRentGroupCode.Name Then
                     obj.Text = ""
                  End If
               End If
            End If
         End If
         If (TypeOf obj Is ComboBox) Then
            obj.listIndex = -1
            obj.Text = ""
         End If
         If (TypeOf obj Is CheckBox) Then
            obj.value = False
         End If
      Next obj
      'If Not mFromLoad Then mLock.UnlockUI: If txtFromRentGroupCode.enabled Then txtFromRentGroupCode(0).SetFocus

   ElseIf pMode = CONST_MODE_RENT_GROUP_CODE_2 Then
      For Each obj In Me
         If (TypeOf obj Is SmartTextBox) Then
            If obj.Name <> txtToEqTypeCode.Name Then
               If obj.Name <> txtToEqTypeName.Name Then
                  If obj.Name <> txtToRentGroupCode.Name Then
                     obj.Text = ""
                  End If
               End If
            End If
         End If
         If (TypeOf obj Is ComboBox) Then
            obj.listIndex = -1
            obj.Text = ""
         End If
         If (TypeOf obj Is CheckBox) Then
            obj.value = False
         End If
      Next obj
      'If Not mFromLoad Then mLock.UnlockUI: If txtToRentGroupCode.enabled Then txtToRentGroupCode(1).SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField_NonClear_Rentgroup")
   Err.Raise gErrhandler.LastErrNo, "ClearField_NonClear_Rentgroup", gErrhandler.LastErrMsg
End Sub



Private Sub cmdFromRentGroupCode_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call RentGroupSearch(CONST_MODE_RENT_GROUP_CODE_1)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFromRentGroupCode_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub RentGroupSearch(ByVal pMode As String)
On Error GoTo ErrHandle
Dim frm As frmEMSS228
Dim sData As String
   
   If pMode = CONST_MODE_RENT_GROUP_CODE_1 Then
   
      If Not ValidateEqTypeCode(CONST_MODE_EQ_TYPE_CODE_1) Then GoTo BEFORE_EXIT
      
      Set frm = New frmEMSS228
      frm.EQ_TYPE_CODE = Trim$(txtFromEqTypeCode.Text)
      Load frm
      If Not frm.LoadFormCancel Then
         frm.show vbModal
         If Not frm.SelectCancel Then
            txtFromRentGroupCode.Text = frm.RENT_GROUP_CODE
            txtFromRentGroupName.Text = frm.RENT_GROUP_NAME
         End If
      End If
      mLock.UnlockUI: If txtFromRentGroupCode.Enabled Then txtFromRentGroupCode.SetFocus
   
   ElseIf pMode = CONST_MODE_RENT_GROUP_CODE_2 Then
   
      If Not ValidateEqTypeCode(CONST_MODE_EQ_TYPE_CODE_1) Then GoTo BEFORE_EXIT
      
      Set frm = New frmEMSS228
      frm.EQ_TYPE_CODE = Trim$(txtFromEqTypeCode.Text)
      Load frm
      If Not frm.LoadFormCancel Then
         frm.show vbModal
         If Not frm.SelectCancel Then
            txtToRentGroupCode.Text = frm.RENT_GROUP_CODE
            txtToRentGroupName.Text = frm.RENT_GROUP_NAME
         End If
      End If
      mLock.UnlockUI: If txtToRentGroupCode.Enabled Then txtToRentGroupCode.SetFocus
   
   End If
   
   Unload frm
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RentGroupSearch")
   Err.Raise gErrhandler.LastErrNo, "RentGroupSearch", gErrhandler.LastErrMsg
End Sub

Private Sub cmdToRentGroupCode_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call RentGroupSearch(CONST_MODE_RENT_GROUP_CODE_2)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdToRentGroupCode_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
