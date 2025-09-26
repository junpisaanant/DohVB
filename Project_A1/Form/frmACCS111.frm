VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS111 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7230
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7230
   ScaleWidth      =   12000
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdDetail 
      Caption         =   "รายละเอียดการลงบัญชี"
      Height          =   375
      Left            =   4020
      TabIndex        =   26
      Top             =   6705
      Width           =   1875
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   10
      Top             =   6705
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6795
      Left            =   0
      TabIndex        =   11
      Top             =   -90
      Width           =   11715
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   1065
         Left            =   90
         TabIndex        =   21
         Top             =   120
         Width           =   11535
         Begin VB.CommandButton cmdCalen 
            Height          =   315
            Left            =   5970
            Picture         =   "frmACCS111.frx":0000
            Style           =   1  'Graphical
            TabIndex        =   5
            Top             =   690
            Width           =   375
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Left            =   2010
            TabIndex        =   1
            Top             =   240
            Width           =   375
         End
         Begin VB.ComboBox cboBudgetYear 
            Height          =   315
            ItemData        =   "frmACCS111.frx":0700
            Left            =   1260
            List            =   "frmACCS111.frx":070D
            Style           =   2  'Dropdown List
            TabIndex        =   3
            Top             =   660
            Width           =   1215
         End
         Begin VB.CommandButton cmdShowDetail 
            Caption         =   "แสดงข้อมูล"
            Height          =   375
            Left            =   10170
            TabIndex        =   6
            Top             =   240
            Width           =   1335
         End
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Left            =   2430
            TabIndex        =   2
            TabStop         =   0   'False
            Top             =   255
            Width           =   3900
            _ExtentX        =   6879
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
            Left            =   1260
            TabIndex        =   0
            Top             =   255
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Left            =   4800
            TabIndex        =   4
            Top             =   690
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   -1  'True
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   4365
            TabIndex        =   24
            Top             =   735
            Width           =   315
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "หน่วยงาน"
            ForeColor       =   &H00FF0000&
            Height          =   330
            Left            =   420
            TabIndex        =   23
            Top             =   300
            Width           =   720
         End
         Begin VB.Label lblBudgetYear 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "ปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   45
            TabIndex        =   22
            Top             =   705
            Width           =   1095
         End
      End
      Begin VB.Frame Frame6 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Enabled         =   0   'False
         Height          =   435
         Left            =   120
         TabIndex        =   12
         Top             =   6240
         Width           =   11475
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   660
            TabIndex        =   13
            TabStop         =   0   'False
            Top             =   60
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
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
         Begin EMS.SmartTextBox txtCreateDate 
            Height          =   315
            Left            =   3480
            TabIndex        =   14
            TabStop         =   0   'False
            Top             =   60
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            Alignment       =   2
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
         Begin EMS.SmartTextBox txtUpdateUser 
            Height          =   315
            Left            =   6420
            TabIndex        =   15
            TabStop         =   0   'False
            Top             =   60
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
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
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9600
            TabIndex        =   16
            TabStop         =   0   'False
            Top             =   60
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            Alignment       =   2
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
         Begin VB.Label lblUpdateUser 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5700
            TabIndex        =   20
            Top             =   120
            Width           =   735
         End
         Begin VB.Label lblUpdateDate 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8640
            TabIndex        =   19
            Top             =   120
            Width           =   915
         End
         Begin VB.Label lblCreateDate 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2820
            TabIndex        =   18
            Top             =   120
            Width           =   855
         End
         Begin VB.Label lblCreateUser 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   120
            TabIndex        =   17
            Top             =   120
            Width           =   555
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   2655
         Left            =   90
         TabIndex        =   7
         Top             =   1350
         Width           =   11535
         _ExtentX        =   20346
         _ExtentY        =   4683
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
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
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmACCS111.frx":0717
         FormatStyle(2)  =   "frmACCS111.frx":0873
         FormatStyle(3)  =   "frmACCS111.frx":0923
         FormatStyle(4)  =   "frmACCS111.frx":09D7
         FormatStyle(5)  =   "frmACCS111.frx":0AAF
         FormatStyle(6)  =   "frmACCS111.frx":0B67
         FormatStyle(7)  =   "frmACCS111.frx":0C47
         ImageCount      =   0
         PrinterProperties=   "frmACCS111.frx":0C67
      End
      Begin GridEX20.GridEX grdData2 
         Height          =   1965
         Left            =   3240
         TabIndex        =   8
         Top             =   4200
         Width           =   5400
         _ExtentX        =   9525
         _ExtentY        =   3466
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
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
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmACCS111.frx":0E3F
         FormatStyle(2)  =   "frmACCS111.frx":0F9B
         FormatStyle(3)  =   "frmACCS111.frx":104B
         FormatStyle(4)  =   "frmACCS111.frx":10FF
         FormatStyle(5)  =   "frmACCS111.frx":11D7
         FormatStyle(6)  =   "frmACCS111.frx":128F
         FormatStyle(7)  =   "frmACCS111.frx":136F
         ImageCount      =   0
         PrinterProperties=   "frmACCS111.frx":138F
      End
   End
   Begin VB.CommandButton cmdConfirmCompound 
      Caption         =   "ยืนยันการผูกพันงบประมาณข้ามปี"
      Height          =   375
      Left            =   30
      TabIndex        =   9
      Top             =   6705
      Width           =   3945
   End
   Begin VB.CommandButton cmdCancelCompound 
      Caption         =   "ยกเลิกการผูกพันงบประมาณข้ามปี"
      Height          =   375
      Left            =   30
      TabIndex        =   25
      Top             =   6705
      Width           =   3945
   End
End
Attribute VB_Name = "frmACCS111"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS111"
Private Const SCREEN_ID = "ACCS111"
Private Const TITLE_NAME = "ผูกพันงบประมาณข้ามปี"
Private Const SERVICE_OPTION_APRROV = "A"
Private Const SERVICE_OPTION_CANCEL = "C"
Private Const MODE_RESERVE = "Reserve"
Private Const MODE_COMPOUND = "Compound"
Private Const MODE_DETAIL = "Detail"
Private Const MODE_INITIAL = "Initial"

Private Enum COL
   C_DOC_TYPE = 0
   C_F101_NO
   C_F101_DATE
   C_RESERVE_DATE
   C_ACC_NAME
   C_EXPENSE_NAME
   C_RESERVE_AMT
   C_RESERVE_ID
   C_BUDGET_YEAR
   C_ORG_FULLCODE
   C_ORG_NAME
   C_ACC_ID
   C_RESERVE_D_ID
   C_COMPOUND_ID
   C_COMPOUND_DATE
   C_ORG_CENTER_FLAG
   C_CREATE_USER
   C_CREATE_DATE
   C_UPDATE_USER
   C_UPDATE_DATE
   C_BUDGET_TYPE
   C_JOURNAL_ID
   C_COUNT
End Enum


Private Enum COL2
   C_SUM_EXPENSE_NAME = 0
   C_SUM_RESERVE_AMT
   C_COUNT
End Enum

Private AccCount As Long
Private ar_ACC_ID() As Long
Private ar_ACC_AMOUNT() As String
Private sCompoundID As String

Private mJournalId As String
Private mOrgCenterFlag As String

Private TotalAmount As Long
Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Dim blnEOF As Boolean
Private Loaded As Boolean

Private mCAccJournal As clsAccJournal
Private sServiceOption As String
Private mClsOrg As clsOrg
Private mCGridEX2 As CGridEX
Private mCArray2 As CgrdArray
Dim blnEOF2 As Boolean

Private mTotalInJr As Double

Private Sub cboBudgetYear_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If mskOrg.text = gConstOrgFormat Then GoTo BEFORE_EXIT
   If GetOrg_Acc(mClsOrg, mskOrg, IIf(gUser.ORG_CENTER = FLAG_Y, ALL_ORG, ONLY_NOT_CENTER_ORG)) Then
      txtOrgName.text = mClsOrg.Org_Name
      mskOrg.text = mClsOrg.ORG_FULLCODE
   Else
      mskOrg.text = gConstOrgFormat
      mLock.UnlockUI
      If mskOrg.Enabled Then mskOrg.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   mskDate.text = gConstMskDate
   Call ClearGrid
   
   If Not LoadCompoundMoney Then
      Call SetLocalMode(MODE_DETAIL)
      'Call ClearGrid
      mLock.UnlockUI
      cboBudgetYear.SetFocus
   Else
      Call SetLocalMode(MODE_RESERVE)
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboBudgetYear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCalen_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
Call ClickCalendar(mskDate)
If Not mLock Is Nothing Then mLock.UnlockUI
If mskDate.Enabled Then mskDate.SetFocus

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

Private Sub cmdCancelCompound_Click()
Dim sJournalDesc As String
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   sServiceOption = SERVICE_OPTION_CANCEL
   If Not ValidateData Then GoTo BEFORE_EXIT
   If MsgBox("ต้องการยกเลิกการผูกพันงบประมาณข้ามปีหรือไม่", _
      vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   
   If Not LookUpAccJournal(sJournalDesc, True) Then GoTo BEFORE_EXIT

   If Not AppryCompound() Then GoTo BEFORE_EXIT
   
'   Call MsgBox(sJournalDesc, vbInformation, "เสร็จสิ้น")
   Call SetLocalMode(MODE_DETAIL)
   Call ClearGrid
   mskDate.text = gConstMskDate
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelCompound_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDetail_Click()
On Error GoTo ErrHandle
Dim frm2 As frmJournalTracking
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set frm2 = New frmJournalTracking
  If Not frm2.SelectCancel Then
      
         frm2.P_ORG_ID = gUser.ORG_ID
         frm2.P_ORG_CENTER = gUser.ORG_CENTER
         frm2.P_DOC_TYPE = "A107"
         frm2.P_DOC_ID = sCompoundID
         frm2.P_SERVICE_OPTION = "T"
         frm2.P_APP_CODE = "A1"
         Load frm2
         Call Openform_Child(frm2, frmMain.hWnd, True)
   End If
 
BEFORE_EXIT:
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
Private Sub cmdFind_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
      
      If Not OnCmdOrgClick(mskOrg, txtOrgName, mClsOrg, ONLY_CENTER_ORG) Then GoTo BEFORE_EXIT
      If cboBudgetYear.text = "" Then GoTo BEFORE_EXIT
      If LoadCompoundMoney Then GoTo BEFORE_EXIT
      Call ClearGrid
      
      mLock.UnlockUI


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


Private Sub cmdShowDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not LoadRMForCompound Then GoTo BEFORE_EXIT
   Call SetLocalMode(MODE_COMPOUND)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdShowDetail_Click")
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

   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID
  
BEFORE_EXIT:
   Loaded = True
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
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   Set mCGridEX2 = New CGridEX
   Set mCArray2 = New CgrdArray
   Set mClsOrg = New clsOrg
   
   mClsOrg.ORG_ID = gUser.ORG_ID
   
   
   mskOrg.text = Format_Org(gUser.ORG_FULLCODE)
   Call GetOrg_Acc(mClsOrg, mskOrg, IIf(gUser.ORG_CENTER = FLAG_Y, ALL_ORG, ONLY_NOT_CENTER_ORG))
   txtOrgName.text = mClsOrg.Org_Name
   cmdCalen.Picture = LoadResPicture("CALENDAR", 0)
   cmdCalen.Visible = True
   mskDate.text = gConstMskDate
   Me.tag = SCREEN_ID
   
   cmdConfirmCompound.tag = "APPROV"
   cmdCancelCompound.tag = "CANCEL_APPROV"
   cmdShowDetail.tag = "SHOW_DETAIL"
   
   Call InitForm_Style(Me, True, True)
   Call initGrid
   Call initGrid2
   Call SetLocalMode(MODE_INITIAL)
   
   If mClsOrg.ORG_CENTER = "Y" Then
         Call LoadDataCBO_BudgetYear(cboBudgetYear, B_CENTER_BUDGET, mClsOrg.ORG_ID)
   Else
      mskOrg.Enabled = False
      cmdFind.Enabled = False
      Call LoadDataCBO_BudgetYear(cboBudgetYear, B_BRANCH_BUDGET, mClsOrg.ORG_ID)
   End If
   cboBudgetYear.listindex = -1
   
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

Private Sub DoExit()
On Error GoTo ErrHandle
   Unload Me
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

m_TotalWidth = 20

   Call Grid_Init_Default(grdData, True, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เอกสาร", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เอกสาร", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่กันเงิน", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสบัญชี", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายการค่าใช้จ่าย", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 3, jgexAlignRight)
   
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, GRID_ROW_HEADER_WIDTH)
   Call mCArray.init(COL.C_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)
   
   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub
Private Sub initGrid2()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Set mCGridEX2 = New CGridEX
Set mCArray2 = New CgrdArray

   Call Grid_Init_Default(grdData2, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายการค่าใช้จ่าย", 13, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 5, jgexAlignRight)
   m_TotalWidth = 18
   Call CrateGrid(grdData2, m_GXColumns, m_TotalWidth, 300)
   Call mCArray2.init(COL2.C_COUNT)
   Call mCGridEX2.InitObject(grdData2, mCArray2, , False)

   mCGridEX2.AutoSortColumn = False
   mCGridEX2.NotColumnResize = True
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function LoadCompoundMoney() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim rowcount2 As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim j As Long
Dim tmpIndex As Long
Dim pCode As String
Dim pMsg As String
Dim cls As clsPipeData
Dim cls2 As clsPipeData
   LoadCompoundMoney = False
   tmpIndex = 0
   TotalAmount = 0
   mTotalInJr = 0
   AccCount = 1
   mCArray.Clear
   mCArray2.Clear
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", cboBudgetYear.text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mClsOrg.ORG_ID) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A1_LstCompoundMoney", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
      
   RowCount = val(SASDGetValue(gSaSc, rcode, "HEADER_ROW_COUNT"))
   Set cls = New clsPipeData
   
   Call cls.init(gSaSc, ColumnPipe, RowCount, COL.C_COUNT, rcode)
   Call cls.SetValue(COL.C_DOC_TYPE, "DOC_TYPE")
   Call cls.SetValue(COL.C_F101_NO, "F101_NO")
   Call cls.SetValue(COL.C_F101_DATE, "F101_DATE")
   Call cls.SetValue(COL.C_RESERVE_DATE, "RESERVE_DATE")
   Call cls.SetValue(COL.C_RESERVE_ID, "RESERVE_ID")
   Call cls.SetValue(COL.C_ACC_NAME, "ACC_NAME")
   Call cls.SetValue(COL.C_EXPENSE_NAME, "EXPENSE_NAME")
   Call cls.SetValue(COL.C_RESERVE_AMT, "RESERVE_AMT")
   Call cls.SetValue(COL.C_BUDGET_YEAR, "BUDGET_YEAR")
   Call cls.SetValue(COL.C_ORG_FULLCODE, "ORG_FULLCODE")
   Call cls.SetValue(COL.C_ORG_NAME, "ORG_NAME")
   Call cls.SetValue(COL.C_ACC_ID, "ACC_ID")
   Call cls.SetValue(COL.C_RESERVE_D_ID, "RESERVE_D_ID")
   Call cls.SetValue(COL.C_COMPOUND_ID, "COMPOUND_ID")
   Call cls.SetValue(COL.C_COMPOUND_DATE, "COMPOUND_DATE")
   Call cls.SetValue(COL.C_CREATE_USER, "CREATE_USER")
   Call cls.SetValue(COL.C_CREATE_DATE, "CREATE_DATETIME")
   Call cls.SetValue(COL.C_UPDATE_USER, "UPDATE_USER")
   Call cls.SetValue(COL.C_UPDATE_DATE, "UPDATE_DATETIME")
   Call cls.SetValue(COL.C_ORG_CENTER_FLAG, "ORG_CENTER")
   Call cls.SetValue(COL.C_BUDGET_TYPE, "BUDGET_TYPE")
   Call cls.SetValue(COL.C_JOURNAL_ID, "JOURNAL_ID")
   
   ReDim pData(COL.C_COUNT) As String
   For i = 0 To RowCount - 1
      pData(COL.C_DOC_TYPE) = cls.GetValue(COL.C_DOC_TYPE)
      pData(COL.C_F101_NO) = cls.GetValue(COL.C_F101_NO)
      pData(COL.C_F101_DATE) = ThaiDate(cls.GetValue(COL.C_F101_DATE))
      pData(COL.C_RESERVE_DATE) = ThaiDate(cls.GetValue(COL.C_RESERVE_DATE))
      pData(COL.C_ACC_NAME) = cls.GetValue(COL.C_ACC_NAME)
      pData(COL.C_EXPENSE_NAME) = cls.GetValue(COL.C_EXPENSE_NAME)
      pData(COL.C_RESERVE_AMT) = Format_Number(cls.GetValue(COL.C_RESERVE_AMT))
      pData(COL.C_ACC_ID) = cls.GetValue(COL.C_ACC_ID)
      pData(COL.C_RESERVE_D_ID) = cls.GetValue(COL.C_RESERVE_D_ID)
      pData(COL.C_ORG_CENTER_FLAG) = cls.GetValue(COL.C_ORG_CENTER_FLAG)
      pData(COL.C_BUDGET_TYPE) = cls.GetValue(COL.C_BUDGET_TYPE)
      
      TotalAmount = TotalAmount + val(UnFormat_Number(pData(COL.C_RESERVE_AMT)))
      
      If pData(COL.C_BUDGET_TYPE) <> CONST_BUDGET_TYPE_I And _
         pData(COL.C_BUDGET_TYPE) <> CONST_BUDGET_TYPE_H Then
         mTotalInJr = mTotalInJr + val(UnFormat_Number(pData(COL.C_RESERVE_AMT)))
      End If
      
      mCArray.Add pData
   
      For j = 1 To i
            If mCArray(i, COL.C_ACC_ID) = mCArray(j, COL.C_ACC_ID) And j <> i Then
               GoTo NEXT_I
            ElseIf j = i Then
               AccCount = AccCount + 1
            End If
         Next j
NEXT_I:
   Next i
   
   mskDate.text = ThaiDate(cls.GetValue(COL.C_COMPOUND_DATE))
   sCompoundID = cls.GetValue(COL.C_COMPOUND_ID)
   mJournalId = cls.GetValue(COL.C_JOURNAL_ID)
   txtCreateUser.text = cls.GetValue(COL.C_CREATE_USER)
   txtCreateDate.text = ThaiDate(cls.GetValue(COL.C_CREATE_DATE))
   txtUpdateUser.text = cls.GetValue(COL.C_UPDATE_USER)
   txtUpdateDate.text = ThaiDate(cls.GetValue(COL.C_UPDATE_DATE))
   mskDate.Enabled = False
   mCGridEX.Rebind

   ReDim ar_ACC_AMOUNT(AccCount - 1) As String
   ReDim ar_ACC_ID(AccCount - 1) As Long
   
   For i = 1 To RowCount
      If i = 1 Then
         ar_ACC_ID(tmpIndex) = mCArray(i, COL.C_ACC_ID)
      Else
         For j = 1 To i
            If mCArray(j, COL.C_ACC_ID) = mCArray(i, COL.C_ACC_ID) And j <> i Then
               GoTo NEXT_I2
            ElseIf j = i Then
               tmpIndex = tmpIndex + 1
               ar_ACC_ID(tmpIndex) = mCArray(i, COL.C_ACC_ID)
            End If
         Next j
      End If
NEXT_I2:
   Next i
   
   For i = 0 To AccCount - 1
      For j = 1 To RowCount
      If ar_ACC_ID(i) = mCArray(j, COL.C_ACC_ID) And Not ( _
         mCArray(j, COL.C_BUDGET_TYPE) = CONST_BUDGET_TYPE_I Or _
         mCArray(j, COL.C_BUDGET_TYPE) = CONST_BUDGET_TYPE_H) Then
         ar_ACC_AMOUNT(i) = Format_Number(val(UnFormat_Number(ar_ACC_AMOUNT(i))) + val(UnFormat_Number(mCArray(j, COL.C_RESERVE_AMT))))
      End If
      Next j
   Next i
   
   rowcount2 = val(SASDGetValue(gSaSc, rcode, "DETAIL_ROW_COUNT"))
   Set cls2 = New clsPipeData
   
   Call cls2.init(gSaSc, ColumnPipe, rowcount2, COL2.C_COUNT, rcode)
   Call cls2.SetValue(COL2.C_SUM_EXPENSE_NAME, "SUM_EXPENSE_NAME")
   Call cls2.SetValue(COL2.C_SUM_RESERVE_AMT, "SUM_RESERVE_AMT")
   ReDim pData(COL2.C_COUNT) As String
   For i = 0 To rowcount2 - 1
      pData(COL2.C_SUM_EXPENSE_NAME) = cls2.GetValue(COL2.C_SUM_EXPENSE_NAME)
      pData(COL2.C_SUM_RESERVE_AMT) = Format_Number(cls2.GetValue(COL2.C_SUM_RESERVE_AMT))
      mCArray2.Add pData
   Next i
   mCGridEX2.Rebind
   
   
   LoadCompoundMoney = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadCompoundMoney")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

'RM = ReserveMoney
Private Function LoadRMForCompound() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim rowcount2 As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim j As Long
Dim tmpIndex As Long
Dim pCode As String
Dim pMsg As String
Dim cls As clsPipeData
Dim cls2 As clsPipeData
   LoadRMForCompound = False
   TotalAmount = 0
   mTotalInJr = 0
   mCArray.Clear
   mCArray2.Clear
   AccCount = 1
   tmpIndex = 0
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", cboBudgetYear.text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mClsOrg.ORG_ID) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A1_LstRsvMnyForCompound", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   RowCount = val(SASDGetValue(gSaSc, rcode, "HEADER_ROW_COUNT"))
   Set cls = New clsPipeData
   
   Call cls.init(gSaSc, ColumnPipe, RowCount, COL.C_COUNT, rcode)
   Call cls.SetValue(COL.C_DOC_TYPE, "DOC_TYPE")
   Call cls.SetValue(COL.C_F101_NO, "F101_NO")
   Call cls.SetValue(COL.C_F101_DATE, "F101_DATE")
   Call cls.SetValue(COL.C_RESERVE_DATE, "RESERVE_DATE")
   Call cls.SetValue(COL.C_RESERVE_ID, "RESERVE_ID")
   Call cls.SetValue(COL.C_ACC_NAME, "ACC_NAME")
   Call cls.SetValue(COL.C_EXPENSE_NAME, "EXPENSE_NAME")
   Call cls.SetValue(COL.C_RESERVE_AMT, "RESERVE_AMT")
   Call cls.SetValue(COL.C_BUDGET_YEAR, "BUDGET_YEAR")
   Call cls.SetValue(COL.C_ORG_FULLCODE, "ORG_FULLCODE")
   Call cls.SetValue(COL.C_ORG_NAME, "ORG_NAME")
   Call cls.SetValue(COL.C_ACC_ID, "ACC_ID")
   Call cls.SetValue(COL.C_RESERVE_D_ID, "RESERVE_D_ID")
   Call cls.SetValue(COL.C_ORG_CENTER_FLAG, "ORG_CENTER_FLAG")
   Call cls.SetValue(COL.C_BUDGET_TYPE, "BUDGET_TYPE")

   
   ReDim pData(COL.C_COUNT) As String
   For i = 0 To RowCount - 1
      pData(COL.C_DOC_TYPE) = cls.GetValue(COL.C_DOC_TYPE)
      pData(COL.C_F101_NO) = cls.GetValue(COL.C_F101_NO)
      pData(COL.C_F101_DATE) = ThaiDate(cls.GetValue(COL.C_F101_DATE))
      pData(COL.C_RESERVE_DATE) = ThaiDate(cls.GetValue(COL.C_RESERVE_DATE))
      pData(COL.C_ACC_NAME) = cls.GetValue(COL.C_ACC_NAME)
      pData(COL.C_EXPENSE_NAME) = cls.GetValue(COL.C_EXPENSE_NAME)
      pData(COL.C_RESERVE_AMT) = Format_Number(cls.GetValue(COL.C_RESERVE_AMT))
      pData(COL.C_ACC_ID) = cls.GetValue(COL.C_ACC_ID)
      pData(COL.C_RESERVE_D_ID) = cls.GetValue(COL.C_RESERVE_D_ID)
      pData(COL.C_ORG_CENTER_FLAG) = cls.GetValue(COL.C_ORG_CENTER_FLAG)
      pData(COL.C_BUDGET_TYPE) = cls.GetValue(COL.C_BUDGET_TYPE)
      
      TotalAmount = TotalAmount + val(UnFormat_Number(pData(COL.C_RESERVE_AMT)))
      
      If pData(COL.C_BUDGET_TYPE) <> CONST_BUDGET_TYPE_I And _
         pData(COL.C_BUDGET_TYPE) <> CONST_BUDGET_TYPE_H Then
         mTotalInJr = mTotalInJr + val(UnFormat_Number(pData(COL.C_RESERVE_AMT)))
      End If
      
      mCArray.Add pData
      For j = 1 To i
         If mCArray(i, COL.C_ACC_ID) = mCArray(j, COL.C_ACC_ID) And j <> i Then
            GoTo NEXT_I
         ElseIf j = i Then
            AccCount = AccCount + 1
         End If
      Next j
NEXT_I:
   Next i

   mCGridEX.Rebind

   ReDim ar_ACC_AMOUNT(AccCount - 1) As String
   ReDim ar_ACC_ID(AccCount - 1) As Long
   
   For i = 1 To RowCount
      If i = 1 Then
         ar_ACC_ID(tmpIndex) = mCArray(i, COL.C_ACC_ID)
      Else
         For j = 1 To i
            If mCArray(j, COL.C_ACC_ID) = mCArray(i, COL.C_ACC_ID) And j <> i Then
               GoTo NEXT_I2
            ElseIf j = i Then
               tmpIndex = tmpIndex + 1
               ar_ACC_ID(tmpIndex) = mCArray(i, COL.C_ACC_ID)
            End If
         Next j
      End If
NEXT_I2:
   Next i
   
   For i = 0 To AccCount - 1
      For j = 1 To RowCount
      If ar_ACC_ID(i) = mCArray(j, COL.C_ACC_ID) And Not ( _
         mCArray(j, COL.C_BUDGET_TYPE) = CONST_BUDGET_TYPE_I Or _
         mCArray(j, COL.C_BUDGET_TYPE) = CONST_BUDGET_TYPE_H) Then
         ar_ACC_AMOUNT(i) = Format_Number(val(UnFormat_Number(ar_ACC_AMOUNT(i))) + val(UnFormat_Number(mCArray(j, COL.C_RESERVE_AMT))))
      End If
      Next j
   Next i
   
   rowcount2 = val(SASDGetValue(gSaSc, rcode, "DETAIL_ROW_COUNT"))
   Set cls2 = New clsPipeData
   
   Call cls2.init(gSaSc, ColumnPipe, rowcount2, COL2.C_COUNT, rcode)
   Call cls2.SetValue(COL2.C_SUM_EXPENSE_NAME, "SUM_EXPENSE_NAME")
   Call cls2.SetValue(COL2.C_SUM_RESERVE_AMT, "SUM_RESERVE_AMT")
   ReDim pData(COL2.C_COUNT) As String
   For i = 0 To rowcount2 - 1
      pData(COL2.C_SUM_EXPENSE_NAME) = cls2.GetValue(COL2.C_SUM_EXPENSE_NAME)
      pData(COL2.C_SUM_RESERVE_AMT) = Format_Number(cls2.GetValue(COL2.C_SUM_RESERVE_AMT))
      mCArray2.Add pData
   Next i
   mCGridEX2.Rebind
   
   LoadRMForCompound = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadRMForCompound")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function AppryCompound() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim i As Long
Dim pData() As String
Dim pCode As String
Dim pMsg As String

   AppryCompound = False

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", sServiceOption) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", cboBudgetYear.text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mClsOrg.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "COMPOUND_ID", sCompoundID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "COMPOUND_DATE", DateDMY2YMD(mskDate.text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TOTAL_AMT", TotalAmount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RECORD_COUNT", grdData.RowCount) Then GoTo BEFORE_EXIT
   'If sServiceOption = SERVICE_OPTION_APRROV Then
   
   If Not mCAccJournal.AddVar_InsAcc(pSASD) Then GoTo BEFORE_EXIT
   
   'End If
   For i = 0 To grdData.RowCount - 1
      If Not SASDAddVar_Array(gSaSc, pSASD, "RESERVE_D_ID", mCArray(i + 1, COL.C_RESERVE_D_ID), i) Then GoTo BEFORE_EXIT
   Next i
   If Not CallService(gSaSc, "A1_ApprCompoundMoney", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_None(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   
   AppryCompound = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadRMForCompound")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set frmACCS111 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Set mClsOrg = New clsOrg
   
   txtOrgName.text = ""
   cboBudgetYear.Clear
   mskDate.text = gConstMskDate
   
   If mCArray.ItemCount > 0 Then
      Call ClearGrid
   End If
   
   cmdConfirmCompound.Visible = True: cmdConfirmCompound.Enabled = False
   cmdCancelCompound.Visible = False: cmdCancelCompound.Enabled = False
   
   cmdShowDetail.Enabled = False
   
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

   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   If Not Trim$(mskOrg) = gConstOrgFormat Then
      If GetOrg_Acc(mClsOrg, mskOrg, IIf(gUser.ORG_CENTER = FLAG_Y, ALL_ORG, ONLY_NOT_CENTER_ORG)) Then
      
         txtOrgName.text = mClsOrg.Org_Name
         mskOrg.text = mClsOrg.ORG_FULLCODE
         
         If mClsOrg.ORG_CENTER = "Y" Then
            If Not LoadDataCBO_BudgetYear(cboBudgetYear, B_BRANCH_BUDGET, mClsOrg.ORG_ID) Then GoTo BEFORE_EXIT
         Else
            If Not LoadDataCBO_BudgetYear(cboBudgetYear, B_BRANCH_BUDGET, mClsOrg.ORG_ID) Then GoTo BEFORE_EXIT
         End If

         If cboBudgetYear.text = "" Then GoTo BEFORE_EXIT
         
         Call ClearGrid
            
         If Not LoadCompoundMoney Then
            Call SetLocalMode(MODE_DETAIL)
            Call ClearGrid
            mLock.UnlockUI
            cmdShowDetail.SetFocus
         Else
            Call SetLocalMode(MODE_RESERVE)
         End If
         
      Else
         mskOrg.text = gConstOrgFormat
         GoTo BEFORE_EXIT
      End If
   End If
   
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

Private Sub ClearGrid()
On Error GoTo ErrHandle
   
   mCArray.Clear
   mCArray2.Clear
   mCGridEX.Rebind
   mCGridEX2.Rebind
   txtCreateDate.text = ""
   txtCreateUser.text = ""
   txtUpdateDate.text = ""
   txtUpdateUser.text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

'###################################################################
'#                    APPROVE & CANCEL_APPROVE ZONE                #
'###################################################################

Private Function LookUpAccJournal(ByRef sJournalDesc As String, Optional bDelete As Boolean) As Boolean
On Error GoTo ErrHandle
Dim sOrgId As String
Dim sBudgetYear As String
Dim sTotalAmt As String
Dim sReceiveDate As String
Dim sEfType As String
Dim AccIndex As Long

Set mCAccJournal = New clsAccJournal
LookUpAccJournal = False

   sBudgetYear = cboBudgetYear.text
   sOrgId = gUser.ORG_ID
   sTotalAmt = UnFormat_Number(mTotalInJr)
   sReceiveDate = DateDMY2YMD(mskDate.text)
   If sServiceOption = SERVICE_OPTION_APRROV Then
      sJournalDesc = "ผูกพันงบประมาณข้ามปี ของปีงบประมาณ " & _
                     sBudgetYear & _
                     " จำนวน " & Format_Number(sTotalAmt) & " บาท"
   ElseIf sServiceOption = SERVICE_OPTION_CANCEL Then
      sJournalDesc = "ยกเลิกผูกพันงบประมาณข้ามปี ของปีงบประมาณ " & _
                     sBudgetYear & _
                     " จำนวน " & Format_Number(sTotalAmt) & " บาท"
   End If
   
   sEfType = "EF18"
   
   Call mCAccJournal.Initialize
   Call mCAccJournal.AddHeader(sBudgetYear, sOrgId, sReceiveDate, sJournalDesc, sEfType, mJournalId)
   
   If sServiceOption = SERVICE_OPTION_APRROV Then
      For AccIndex = 0 To AccCount - 1
         Call mCAccJournal.AddJrDetail("D", Trim$(UnFormat_Number(ar_ACC_AMOUNT(AccIndex))), Trim$(ar_ACC_ID(AccIndex)), "", "", "")
      Next AccIndex
      Call mCAccJournal.AddJrDetail("C", sTotalAmt, "", "M165", "", "")
   ElseIf sServiceOption = SERVICE_OPTION_CANCEL Then
      For AccIndex = 0 To AccCount - 1
         Call mCAccJournal.AddJrDetail("C", Trim$(UnFormat_Number(ar_ACC_AMOUNT(AccIndex))), Trim$(ar_ACC_ID(AccIndex)), "", "", "")
      Next AccIndex
      Call mCAccJournal.AddJrDetail("D", sTotalAmt, "", "M165", "", "")
   End If
   
   If (Not bDelete And Not CheckNoBudgetPO) Then
      If Not mCAccJournal.ShowLookUpAccJR Then GoTo BEFORE_EXIT
   End If

LookUpAccJournal = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LookUpAccJournal")
   Err.Raise gErrhandler.LastErrNo, "LookUpAccJournal", gErrhandler.LastErrMsg
End Function

Private Sub cmdConfirmCompound_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim sJournalDesc As String
   sServiceOption = SERVICE_OPTION_APRROV
   If Not ValidateData Then GoTo BEFORE_EXIT
   
   If Not LookUpAccJournal(sJournalDesc) Then GoTo BEFORE_EXIT
   
   If Not AppryCompound() Then GoTo BEFORE_EXIT
   
   If Not LoadCompoundMoney Then GoTo BEFORE_EXIT
   Call SetLocalMode(MODE_RESERVE)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSendToCenter_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
ValidateData = False

   If Not Validate_Org(mskOrg, True, "หน่วยงาน") Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblOrg.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If mskOrg.Visible = True And mskOrg.Enabled = True Then
         mskOrg.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate.text, True, , lblDate.Caption, , True) Then
      mLock.UnlockUI
      If mskDate.Visible = True And mskDate.Enabled = True Then
         mskDate.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If


ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub SetLocalMode(pData As String)
On Error GoTo ErrHandle
   
   If pData = MODE_RESERVE Then
      cmdCancelCompound.Enabled = True
      cmdConfirmCompound.Enabled = False
      cmdShowDetail.Enabled = False
      cmdCancelCompound.Visible = True
      cmdConfirmCompound.Visible = False
      mskDate.Enabled = False
      cmdCalen.Enabled = False
      If mJournalId <> "" Then
        cmdDetail.Visible = True
        cmdDetail.Enabled = True
      Else
        cmdDetail.Visible = False
        cmdDetail.Enabled = False
      End If
      
   ElseIf pData = MODE_COMPOUND Then
      cmdCancelCompound.Enabled = False
      cmdConfirmCompound.Enabled = True
      cmdShowDetail.Enabled = False
      cmdCancelCompound.Visible = False
      cmdConfirmCompound.Visible = True
      mskDate.Enabled = True
      cmdCalen.Enabled = True
      cmdDetail.Visible = False
      cmdDetail.Enabled = False
      
   ElseIf pData = MODE_DETAIL Then
      cmdCancelCompound.Enabled = False
      cmdConfirmCompound.Enabled = False
      cmdShowDetail.Enabled = True
      cmdCancelCompound.Visible = False
      cmdConfirmCompound.Visible = True
      mskDate.Enabled = True
      cmdCalen.Enabled = True
      cmdDetail.Visible = False
      cmdDetail.Enabled = False
      
   ElseIf pData = MODE_INITIAL Then
      cmdCancelCompound.Enabled = False
      cmdConfirmCompound.Enabled = False
      cmdShowDetail.Enabled = False
      mskDate.Enabled = False
      cmdCalen.Enabled = False
      cmdDetail.Visible = False
      cmdDetail.Enabled = False
      
   End If
   
   If mCArray.ItemCount <= 0 Then
      grdData.Enabled = False
      grdData2.Enabled = False
   Else
      grdData.Enabled = True
      grdData2.Enabled = True
   End If
   
   If (gUser.ORG_CENTER = "Y" And mClsOrg.ORG_CENTER = "Y") Or (gUser.ORG_ID = mClsOrg.ORG_ID) Then

   Else
      cmdConfirmCompound.Enabled = False
      cmdCancelCompound.Enabled = False
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Function CheckNoBudgetPO() As Boolean
On Error GoTo ErrHandle
   Dim i As Long
   
   CheckNoBudgetPO = False
   
   If Not mCArray Is Nothing Then
      For i = 1 To mCArray.ItemCount
         If mCArray(i, COL.C_BUDGET_TYPE) <> CONST_BUDGET_TYPE_I And _
            mCArray(i, COL.C_BUDGET_TYPE) <> CONST_BUDGET_TYPE_H Then
            Exit For
         End If
      Next i
      
      If i > mCArray.ItemCount Then
         CheckNoBudgetPO = True
      End If
   End If
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckNoBudgetPO")
   Err.Raise gErrhandler.LastErrNo, "CheckNoBudgetPO", gErrhandler.LastErrMsg
End Function
