VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS104s 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ข้อมูลการกันเงินงบประมาณ [frmACCS104s]"
   ClientHeight    =   7365
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   9330
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6959.056
   ScaleMode       =   0  'User
   ScaleWidth      =   9330
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   60
      TabIndex        =   17
      Top             =   6930
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   7950
      TabIndex        =   18
      Top             =   6930
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   6825
      Left            =   60
      TabIndex        =   0
      Top             =   60
      Width           =   9225
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   2775
         Left            =   0
         TabIndex        =   19
         Top             =   60
         Width           =   9225
         Begin EMS.ComboSelect cboType 
            Height          =   315
            Left            =   1710
            TabIndex        =   27
            Top             =   2310
            Width           =   3915
            _ExtentX        =   6906
            _ExtentY        =   556
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin VB.ComboBox cboBudgetYear 
            Height          =   315
            Left            =   1710
            Style           =   2  'Dropdown List
            TabIndex        =   1
            Top             =   330
            Width           =   1275
         End
         Begin VB.CommandButton cmdAccCode 
            Caption         =   "..."
            Height          =   315
            Left            =   2430
            TabIndex        =   12
            Top             =   1920
            Width           =   375
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Left            =   2490
            TabIndex        =   3
            Top             =   750
            Width           =   375
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   285
            Left            =   7620
            TabIndex        =   14
            Top             =   780
            Width           =   1335
         End
         Begin VB.CommandButton cmdCalen_To 
            Height          =   315
            Left            =   6285
            Style           =   1  'Graphical
            TabIndex        =   8
            Top             =   1140
            Width           =   375
         End
         Begin VB.CommandButton cmdCalen 
            Height          =   315
            Left            =   2910
            Style           =   1  'Graphical
            TabIndex        =   6
            Top             =   1140
            Width           =   375
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   285
            Left            =   7620
            TabIndex        =   15
            Top             =   1170
            Width           =   1335
         End
         Begin EMS.SmartTextBox txtDocNo 
            Height          =   315
            Left            =   1710
            TabIndex        =   9
            Top             =   1530
            Width           =   2115
            _ExtentX        =   3731
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            MaxLength       =   20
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
            Left            =   1710
            TabIndex        =   5
            Top             =   1140
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate_To 
            Height          =   315
            Left            =   5070
            TabIndex        =   7
            Top             =   1140
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Left            =   2910
            TabIndex        =   4
            TabStop         =   0   'False
            Top             =   750
            Width           =   4260
            _ExtentX        =   7514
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
            Left            =   1710
            TabIndex        =   2
            Top             =   750
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtAccCode 
            Height          =   315
            Left            =   1710
            TabIndex        =   11
            Top             =   1920
            Width           =   675
            _ExtentX        =   1191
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
         Begin EMS.SmartTextBox txtAccName 
            Height          =   315
            Left            =   2880
            TabIndex        =   13
            TabStop         =   0   'False
            Top             =   1920
            Width           =   4305
            _ExtentX        =   7594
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
         Begin EMS.SmartTextBox txtPvNo 
            Height          =   315
            Left            =   5070
            TabIndex        =   10
            Top             =   1530
            Width           =   2115
            _ExtentX        =   3731
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            MaxLength       =   20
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
         Begin VB.Label lblPvNo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่ใบสำคัญ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4035
            TabIndex        =   28
            Top             =   1590
            Width           =   960
         End
         Begin VB.Label lblBudgetYear 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   735
            TabIndex        =   26
            Top             =   390
            Width           =   870
         End
         Begin VB.Label lblType 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รายการค่าใช้จ่าย"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   420
            TabIndex        =   25
            Top             =   2370
            Width           =   1185
         End
         Begin VB.Label lblAccount 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รหัสบัญชี"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   975
            TabIndex        =   24
            Top             =   1980
            Width           =   630
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หน่วยงาน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   915
            TabIndex        =   23
            Top             =   810
            Width           =   690
         End
         Begin VB.Label lblF101No 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่ พ.1-01"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   750
            TabIndex        =   22
            Top             =   1590
            Width           =   855
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4830
            TabIndex        =   21
            Top             =   1200
            Width           =   180
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่กันเงิน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   795
            TabIndex        =   20
            Top             =   1200
            Width           =   810
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   3975
         Left            =   0
         TabIndex        =   16
         Top             =   2820
         Width           =   9210
         _ExtentX        =   16245
         _ExtentY        =   7011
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
         FormatStyle(1)  =   "frmACCS104s.frx":0000
         FormatStyle(2)  =   "frmACCS104s.frx":015C
         FormatStyle(3)  =   "frmACCS104s.frx":020C
         FormatStyle(4)  =   "frmACCS104s.frx":02C0
         FormatStyle(5)  =   "frmACCS104s.frx":0398
         FormatStyle(6)  =   "frmACCS104s.frx":0450
         FormatStyle(7)  =   "frmACCS104s.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS104s.frx":0550
      End
   End
End
Attribute VB_Name = "frmACCS104s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS104s"
Private Const SCREEN_ID = "ACCS104s"
Private Const TITLE_NAME = "ข้อมูลการกันเงินงบประมาณ"
Private mClsExp As clsExpense

Private Enum COL
   C_RESERVE_DATE = 0
   C_DOC_TYPE
   C_F101_NO
   C_ACC_CODE
   C_EXP_NAME
   C_RESERVE_AMT
   C_ACC_NAME
   C_RESERVE_ID
   count
End Enum

Private Enum COL_ACC
   ACC_ID
   acc_code
   acc_name
   C_COUNT
End Enum

Private s_BudgetYear As String
Private s_RESERVE_ID As String
Private mClsOrg As clsOrg
Private s_ACC_ID As String
Private s_EXP_ID As String
Private m_Org_ID As String
Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private engine As String
Dim blnEOF As Boolean
Dim m_Cancel As Boolean

Public Property Get g_RESERVE_ID()
   g_RESERVE_ID = s_RESERVE_ID
End Property

Public Property Let g_Org_ID(g_Org_ID As String)
   m_Org_ID = g_Org_ID
End Property

Public Property Get s_Org_ID() As String
   s_Org_ID = m_Org_ID
End Property

Public Property Get s_Org_Center() As String
   If Not mClsOrg Is Nothing Then
      If mClsOrg.ORG_CENTER <> "" Then
         s_Org_Center = mClsOrg.ORG_CENTER
      Else
         s_Org_Center = gUser.ORG_CENTER
      End If
   Else
      s_Org_Center = gUser.ORG_CENTER
   End If
End Property

Public Property Get g_budget_year()
   g_budget_year = s_BudgetYear
End Property

Public Property Get SelectCancel() As Boolean
   SelectCancel = m_Cancel
End Property

Private Sub cboBudgetYear_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If s_BudgetYear = cboBudgetYear.text Then GoTo BEFORE_EXIT
   
   mCArray.Clear
   mCGridEX.Rebind
   
   Call mClsExp.Init(m_Org_ID, cboBudgetYear.text, Exp_All, CStr(IIf(gUser.ORG_CENTER = FLAG_N, FLAG_Y, "")))
   Call LoadComboData

   txtAccCode.text = ""
   txtAccName.text = ""
   s_ACC_ID = ""

   s_BudgetYear = cboBudgetYear.text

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

Private Sub cmdClear_Click()
On Error GoTo ErrHandle

   Call ClearField
   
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

   m_Cancel = True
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

   Call OnCmdOrgClick(mskOrg, txtOrgName, mClsOrg)
   
   If mClsOrg.ORG_CENTER = "Y" Then
      Call LoadDataCBO_BudgetYear(cboBudgetYear, B_CENTER_BUDGET, mClsOrg.ORG_ID)
   Else
      Call LoadDataCBO_BudgetYear(cboBudgetYear, B_BRANCH_BUDGET, mClsOrg.ORG_ID)
   End If
      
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

Private Sub cmdAccCode_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
Dim frm As frmACCS522
Dim sOrgCode As String

   Set frm = New frmACCS522
   
   If Not cboBudgetYear.text = "" Then
      frm.BUDGET_YEAR = cboBudgetYear.text
      frm.Show vbModal
      
      If Not frm.SelectCancel Then
         txtAccCode.text = frm.gAcc_code
         txtAccName.text = frm.gAcc_name
         s_ACC_ID = frm.gAcc_id
         mLock.UnlockUI
         If txtAccCode.Enabled Then txtAccCode.SetFocus
      End If
      
   Else
      Call GetResMsg(0, GetMsg(Reguire_OptionButton, lblBudgetYear.Caption, "โปรดเลือก"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   End If

Unload frm

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAccCode_Click")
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
   
   If cboType.listindex <= 0 Then
      s_EXP_ID = ""
   Else
      s_EXP_ID = mClsExp.EXP_ID(cboType.value)
   End If
   
   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not LoadData Then GoTo BEFORE_EXIT
   
   If grdData.RowCount > 0 Then
      cmdSelect.Enabled = True
   Else
      cmdSelect.Enabled = False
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

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle
   
   s_BudgetYear = cboBudgetYear.text
   s_RESERVE_ID = mCArray(grdData.row, C_RESERVE_ID)
   m_Cancel = False
   Call DoExit
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSelect_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   Set mClsExp = New clsExpense
   Set mClsOrg = New clsOrg
   
   Call mClsExp.Init(m_Org_ID, cboBudgetYear.text, Exp_All, CStr(IIf(gUser.ORG_CENTER = FLAG_N, FLAG_Y, "")))
   cmdCalen.Picture = LoadResPicture("CALENDAR", 0)
   cmdCalen.Visible = True
   cmdCalen_To.Picture = LoadResPicture("CALENDAR", 0)
   cmdCalen_To.Visible = True
   
   Me.tag = SCREEN_ID
   Me.Caption = SetFormCaption(TITLE_NAME, SCREEN_ID)
   
   mClsOrg.ORG_ID = gUser.ORG_ID
   mClsOrg.ORG_CENTER = gUser.ORG_CENTER
   
   Call InitForm_Style(Me, True, True)
   Call initGrid
   Call LoadComboData
   
   mskOrg.text = Format_Org(gUser.ORG_FULLCODE)
   txtOrgName.text = gUser.Org_name
   
   If gUser.ORG_CENTER = "Y" Then
      Call LoadDataCBO_BudgetYear(cboBudgetYear, B_CENTER_BUDGET, mClsOrg.ORG_ID)
   Else
      Call LoadDataCBO_BudgetYear(cboBudgetYear, B_BRANCH_BUDGET, mClsOrg.ORG_ID)
   End If

   
   If gUser.ORG_CENTER = "N" Then
      mskOrg.Enabled = False
      cmdFind.Enabled = False
   Else
      mskOrg.Enabled = True
      cmdFind.Enabled = True
   End If
   If grdData.RowCount > 0 Then
      cmdSelect.Enabled = True
   Else
      cmdSelect.Enabled = False
   End If
   m_Cancel = True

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

Private Sub CmdCalen_To_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClickCalendar(mskDate_To)
   If Not mLock Is Nothing Then mLock.UnlockUI
   If mskDate_To.Enabled Then mskDate_To.SetFocus
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "CmdCalen_To_Click")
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

   m_TotalWidth = 21
   Call Grid_Init_Default(grdData, True, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่กันเงิน", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เอกสาร", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสบัญชี", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายการค่าใช้จ่าย", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 3, jgexAlignRight)
   
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 200)
   Call mCArray.Init(COL.count)
   Call mCGridEX.InitObject(grdData, mCArray, , False)
   
   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True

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
Dim pData() As String
Dim i As Long
Dim pCode As String
Dim pMsg As String
Dim cls As clsPipeData

   LoadData = False
   
   mCArray.Clear
   mCGridEX.Rebind
 
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
  
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", m_Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "F101_NO", Trim$(txtDocNo.text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PV_NO", Trim$(txtPvNo.text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RESERVE_DATE_FR", DateDMY2YMD(Trim$(mskDate.text))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RESERVE_DATE_TO", DateDMY2YMD(Trim$(mskDate_To.text))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ACC_ID", s_ACC_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EXP_ID", s_EXP_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", cboBudgetYear.text) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "A1_LstReserveMoney", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
  
   RowCount = Val(SASDGetValue(gSaSc, rcode, ROW_COUNT))

   Set cls = New clsPipeData
   Call cls.Init(gSaSc, columnpipe, RowCount, COL.count, rcode)
   Call cls.SetValue(COL.C_RESERVE_DATE, "RESERVE_DATE")
   Call cls.SetValue(COL.C_RESERVE_ID, "RESERVE_ID")
   Call cls.SetValue(COL.C_DOC_TYPE, "DOC_TYPE")
   Call cls.SetValue(COL.C_F101_NO, "F101_NO")
   Call cls.SetValue(COL.C_ACC_CODE, "ACC_CODE")
   Call cls.SetValue(COL.C_ACC_NAME, "ACC_NAME")
   Call cls.SetValue(COL.C_EXP_NAME, "EXP_NAME")
   Call cls.SetValue(COL.C_RESERVE_AMT, "RESERVE_AMT")

   mCArray.Clear
   ReDim pData(COL.count) As String
   For i = 0 To RowCount - 1
      pData(COL.C_RESERVE_DATE) = ThaiDate(cls.GetValue(COL.C_RESERVE_DATE))
      pData(COL.C_DOC_TYPE) = cls.GetValue(COL.C_DOC_TYPE)
      pData(COL.C_F101_NO) = cls.GetValue(COL.C_F101_NO)
      pData(COL.C_ACC_CODE) = cls.GetValue(COL.C_ACC_CODE)
      pData(COL.C_EXP_NAME) = cls.GetValue(COL.C_EXP_NAME)
      pData(COL.C_RESERVE_AMT) = Format_Number(cls.GetValue(COL.C_RESERVE_AMT))
      pData(COL.C_ACC_NAME) = cls.GetValue(COL.C_ACC_NAME)
      pData(COL.C_RESERVE_ID) = cls.GetValue(COL.C_RESERVE_ID)
      mCArray.Add pData
   Next i

   mCGridEX.Rebind
   
   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set frmACCS104s = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub LoadComboData()
On Error GoTo ErrHandle
   Call mClsExp.LoadData_CboExpenseName(cboType, True)
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadComboData")
   Err.Raise gErrhandler.LastErrNo, "LoadComboData", gErrhandler.LastErrMsg
End Sub

Private Sub grdData_DblClick()
On Error GoTo ErrHandle

   If grdData.RowCount <= 0 Then GoTo BEFORE_EXIT
   s_BudgetYear = cboBudgetYear.text
   s_RESERVE_ID = mCArray(grdData.row, C_RESERVE_ID)
   m_Cancel = False
   Call DoExit
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function validate_Acc() As Boolean
On Error GoTo ErrHandle

   validate_Acc = False
   
   If cboBudgetYear.text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ", "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
      
   validate_Acc = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "validate_Acc")
   Err.Raise gErrhandler.LastErrNo, "validate_Acc", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim WhichErr As Enum_ErrorType

   ValidateData = False

   If Trim$(mskOrg.text) = gConstOrgFormat Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblOrg.Caption, "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If mskOrg.Visible And mskOrg.Enabled Then mskOrg.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Trim$(mskOrg.text) = gConstOrgFormat Then
      If GetOrg_Acc(mClsOrg, mskOrg, ALL_ORG) Then
         txtOrgName.text = mClsOrg.Org_name
         mskOrg.text = mClsOrg.ORG_FULLCODE
         m_Org_ID = mClsOrg.ORG_ID
      Else
         mskOrg.text = gConstOrgAddressFormat
         txtOrgName.text = ""
         m_Org_ID = ""
         mLock.UnlockUI
         If mskOrg.Visible And mskOrg.Enabled Then
            mskOrg.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
'   If Not AccValidate_Date(mskDate, "วันที่(จาก) ", True, True) Then
'      mLock.UnlockUI
'      If mskDate.Visible And mskDate.Enabled Then
'         mskDate.SetFocus
'      End If
'      GoTo BEFORE_EXIT
'   End If
      
   If Not AccValidate_Date_FromTo_Ex(mskDate, mskDate_To, "วันที่(จาก) ", "วันที่ (ถึง) ", False, False, , WhichErr) Then
      Select Case WhichErr
         Case ERR_TYPE_FROM
            mLock.UnlockUI
            If mskDate.Visible And mskDate.Enabled Then
               mskDate.SetFocus
            End If
            GoTo BEFORE_EXIT
         Case ERR_TYPE_TO
            mLock.UnlockUI
            If mskDate_To.Visible And mskDate_To.Enabled Then
               mskDate_To.SetFocus
            End If
            GoTo BEFORE_EXIT
      End Select
   End If
   
'   If mskDate.text <> gConstMskDate And mskDate_To.text <> gConstMskDate Then
'     If GetBudgetYear(mskDate.text) <> GetBudgetYear(mskDate_To.text) Or GetBudgetYear(mskDate.text) <> cboBudgetYear.text Or GetBudgetYear(mskDate_To.text) <> cboBudgetYear.text Then
'        Call GetResMsg(0, GetMsg(Invalid_Data, "ช่วงวันที่กันเงิน", "[ต้องอยู่ในปีงบประมาณเดียวกัน]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'        mLock.UnlockUI
'        mskDate.SetFocus
'        GoTo BEFORE_EXIT
'     End If
'   End If
'   If mskDate.text <> gConstMskDate And mskDate_To.text = gConstMskDate Then
'      mskDate_To.text = mskDate.text
'   End If
   
   ValidateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
   
   For Each obj In Me
      
      If TypeOf obj Is SmartTextBox Then
         If obj.name <> "txtOrgName" Or gUser.ORG_CENTER = "Y" Then obj.text = ""
      ElseIf TypeOf obj Is MaskEdBox Then
         If obj.name <> "mskOrg" Or gUser.ORG_CENTER = "Y" Then obj.text = ClearMskEd(obj)
      End If
   Next
   
   If cboBudgetYear.ListCount > 0 Then
      cboBudgetYear.listindex = 0
   Else
      cboBudgetYear.listindex = -1
   End If
   
   cboType.listindex = -1
   
   Call ClearGrid
   
   mLock.UnlockUI: If mskOrg.Enabled Then mskOrg.SetFocus
   
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle

   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   If grdData.RowCount > 0 Then
      cmdSelect.Enabled = True
   Else
      cmdSelect.Enabled = False
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_Change()
On Error GoTo ErrHandle

   ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
   Err.Raise gErrhandler.LastErrNo, "mskDate_Change", gErrhandler.LastErrMsg
End Sub

Private Sub mskDate_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDate)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_To_Change()
On Error GoTo ErrHandle

   mCArray.Clear
   mCGridEX.Rebind
   
   cmdSelect.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_To_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_To_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDate_To)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_To_GotFocus")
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
   txtOrgName.text = ""
   m_Org_ID = ""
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
      If GetOrg_Acc(mClsOrg, mskOrg, ALL_ORG) Then
         txtOrgName.text = mClsOrg.Org_name
         mskOrg.text = mClsOrg.ORG_FULLCODE
         m_Org_ID = mClsOrg.ORG_ID
         If mClsOrg.ORG_CENTER = "Y" Then
            Call LoadDataCBO_BudgetYear(cboBudgetYear, B_CENTER_BUDGET, mClsOrg.ORG_ID)
         Else
            Call LoadDataCBO_BudgetYear(cboBudgetYear, B_BRANCH_BUDGET, mClsOrg.ORG_ID)
         End If
      Else
         mClsOrg.ORG_ID = ""
         mskOrg.text = gConstOrgFormat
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

Private Sub txtAccCode_Change()
On Error GoTo ErrHandle
   
   txtAccName.text = ""
   s_ACC_ID = ""
   ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAccCode_Change")
   Err.Raise gErrhandler.LastErrNo, "txtAccCode_Change", gErrhandler.LastErrMsg
End Sub

Private Sub txtAccCode_Keypress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

      If KeyAscii <> 13 Then GoTo BEFORE_EXIT
      If txtAccCode.text = "" Then GoTo BEFORE_EXIT
      
      If Not validate_Acc Then GoTo BEFORE_EXIT
      Call LoadGetAcc
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtAccCode_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function LoadGetAcc()
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim cls As clsPipeData
Dim RowCount As Long
Dim i As Long
Dim pData() As String
Dim AccGenusID As String
Dim accCategoryId As String

   pSASD = gSaSc.SASDAlloc
   

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", gUser.ORG_CENTER) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", cboBudgetYear.text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mClsOrg.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ACC_CODE", Trim$(txtAccCode.text)) Then GoTo BEFORE_EXIT

   
   If Not CallService(gSaSc, "A5_LstAccountLookup", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   

   RowCount = Val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))
   
   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, columnpipe, RowCount, COL_ACC.C_COUNT, rcode) Then GoTo BEFORE_EXIT
   Call cls.SetValue(COL_ACC.ACC_ID, "ACC_ID")
   Call cls.SetValue(COL_ACC.acc_code, "ACC_CODE")
   Call cls.SetValue(COL_ACC.acc_name, "ACC_NAME")
   
   ReDim pData(COL.count) As String

   For i = 0 To RowCount - 1
      s_ACC_ID = cls.GetValue(COL_ACC.ACC_ID)
      txtAccCode.text = cls.GetValue(COL_ACC.acc_code)
      txtAccName.text = cls.GetValue(COL_ACC.acc_name)
      
      mCArray.Add pData
   Next i

   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub txtDocNo_Change()
On Error GoTo ErrHandle
   ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_Click")
   Err.Raise gErrhandler.LastErrNo, "txtDocNo_Click", gErrhandler.LastErrMsg
End Sub

Private Sub txtPvNo_Change()
On Error GoTo ErrHandle

   ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPvNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPvNo_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtPvNo)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPvNo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
