VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS230 
   BackColor       =   &H80000014&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   5340
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   9210
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5340
   ScaleWidth      =   9210
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   7920
      TabIndex        =   14
      Top             =   4920
      Width           =   1215
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   0
      TabIndex        =   13
      Top             =   4920
      Width           =   1215
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1785
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   9135
      Begin VB.CommandButton cmdOrg 
         Caption         =   "..."
         Height          =   320
         Left            =   2685
         TabIndex        =   19
         Top             =   240
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   3090
         Style           =   1  'Graphical
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   1320
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   1
         Left            =   5820
         Style           =   1  'Graphical
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   1320
         Width           =   375
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   315
         Left            =   7710
         TabIndex        =   1
         Top             =   240
         Width           =   1215
      End
      Begin EMS.SmartTextBox txtRcpNo 
         Height          =   315
         Left            =   4695
         TabIndex        =   5
         Top             =   960
         Width           =   2145
         _ExtentX        =   3784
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
         Index           =   0
         Left            =   1980
         TabIndex        =   6
         Top             =   1320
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
         Left            =   4695
         TabIndex        =   7
         Top             =   1320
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
      Begin EMS.SmartTextBox txtBudgetYear 
         Height          =   315
         Left            =   1980
         TabIndex        =   17
         Top             =   960
         Width           =   705
         _ExtentX        =   1244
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
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Left            =   3090
         TabIndex        =   20
         TabStop         =   0   'False
         Top             =   240
         Width           =   4230
         _ExtentX        =   7461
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
      Begin MSMask.MaskEdBox mskOrgCode 
         Height          =   300
         Left            =   1980
         TabIndex        =   21
         Top             =   240
         Width           =   675
         _ExtentX        =   1191
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtDocTypeName 
         Height          =   315
         Left            =   1980
         TabIndex        =   16
         TabStop         =   0   'False
         Top             =   600
         Width           =   4875
         _ExtentX        =   8599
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
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   315
         Left            =   7710
         TabIndex        =   2
         Top             =   600
         Width           =   1215
      End
      Begin VB.Label lblLocation 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1080
         TabIndex        =   18
         Top             =   960
         Width           =   870
      End
      Begin VB.Label lbl 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึงวันที่"
         Height          =   195
         Left            =   4125
         TabIndex        =   12
         Top             =   1320
         Width           =   495
      End
      Begin VB.Label lblDate 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่บันทึกใบเสร็จรับเงิน"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   120
         TabIndex        =   11
         Top             =   1320
         Width           =   1755
      End
      Begin VB.Label lblInvoice_NO 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่ใบเสร็จรับเงิน"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3255
         TabIndex        =   9
         Top             =   960
         Width           =   1365
      End
      Begin VB.Label lblDepartment 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "หน่วยงาน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1200
         TabIndex        =   8
         Top             =   240
         Width           =   690
      End
      Begin VB.Label lblReceiptType 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ประเภทรายรับ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   855
         TabIndex        =   10
         Top             =   600
         Width           =   1020
      End
   End
   Begin GridEX20.GridEX grdData 
      Height          =   3000
      Left            =   0
      TabIndex        =   15
      Top             =   1845
      Width           =   9135
      _ExtentX        =   16113
      _ExtentY        =   5292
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
      FormatStyle(1)  =   "frmACCS230.frx":0000
      FormatStyle(2)  =   "frmACCS230.frx":015C
      FormatStyle(3)  =   "frmACCS230.frx":020C
      FormatStyle(4)  =   "frmACCS230.frx":02C0
      FormatStyle(5)  =   "frmACCS230.frx":0398
      FormatStyle(6)  =   "frmACCS230.frx":0450
      FormatStyle(7)  =   "frmACCS230.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmACCS230.frx":0550
   End
End
Attribute VB_Name = "frmACCS230"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmACCS230"
Private Const SCREEN_ID = "ACCS230"
Private Const TITLE_NAME = "ข้อมูลใบเสร็จรับเงิน"

Private Enum COL
   CHK
   RENT_YYYYMM
   DOC_BUDGET_YEAR
   RCP_BUDGET_YEAR
   RCP_DATE
   RCP_NO
   RCP_DESC
   RCP_REF_DOC
   CHEQUE_NO
   TRANS_DATE
   RCP_AMT
   RCP_ID
   CHEQUE_ID
   TRANS_FLAG
   BANK_TRANSF_FLAG
   DUES_AMT
   BOOK_BANK_TYPE
   count
End Enum

Private Enum DATE_INDEX
   START_DATE = 0
   END_DATE = 1
End Enum

Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private mSelectArray As CgrdArray
Private mLock As ClsLockUI
Private m_CANCEL As Boolean
Private mRefDocType As String
Private mRcDonNO As String
Private mBudgetYear As String
Private mDocTypeName As String
Private mClsOrg As New clsOrg
Private mRevenueTypeId As String

Public Property Get pMArray() As CgrdArray
   Set pMArray = mCArray
End Property

Public Property Get pCancel() As Boolean
   pCancel = m_CANCEL
End Property

Public Property Get pRevenueTypeId() As String
   pRevenueTypeId = mRevenueTypeId
End Property

Public Property Get pDocTypeName() As String
   pDocTypeName = mDocTypeName
End Property

Public Property Let pBudgetYear(sVal As String)
   mBudgetYear = sVal
End Property

Public Property Set pSelectArray(val As CgrdArray)
   Set mSelectArray = val
End Property

Public Property Let pRevenueTypeId(sVal As String)
   mRevenueTypeId = sVal
End Property

Public Property Let pDocTypeName(sVal As String)
   mDocTypeName = sVal
End Property

'================================= Sub Program =================================

Private Sub DoExit()
On Error GoTo ErrHandle

   Me.Hide

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่าประจำเดือน/ปี", 0, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่าปีงบประมาณ", 0, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบฯ ตามใบเสร็จฯ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ใบเสร็จรับเงิน", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบเสร็จรับเงิน", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายละเอียดใบเสร็จ", 7, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เอกสารอ้างอิงการชำระ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เช็คนำฝาก", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่นำฝาก/โอนเงิน", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 3, jgexAlignRight)
   
   m_TotalWidth = 17
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   
   Call mCArray.Init(COL.count)
      
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   grdData.AllowEdit = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub cmdClear_Click()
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
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_GotFocus(Index As Integer)
On Error GoTo ErrHandle
   
   Call SetHighLightMaskEdBox(mskDate(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Function ValidateData()
On Error GoTo ErrHandle
   Dim errType As Enum_ErrorType
   
   If Not AccValidate_Org_Ex(mskOrgCode, txtOrgName, "หน่วยงาน", True) Then
      mLock.UnlockUI
      mskOrgCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtBudgetYear.Text, "ปีงบประมาณ", 4, 4, True) Then
      mLock.UnlockUI
      txtBudgetYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtRcpNo.Text, "เลขที่ใบเสร็จรับเงิน", 1, 20, False) Then
      mLock.UnlockUI
      txtRcpNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_FromTo(mskDate(DATE_INDEX.START_DATE).Text, mskDate(DATE_INDEX.END_DATE).Text, _
                                   "วันที่บันทึกใบเสร็จรับเงิน", "ถึงวันที่", , , , errType) Then
      mLock.UnlockUI
      If errType = ERR_TYPE_FROM Then
         mskDate(DATE_INDEX.START_DATE).SetFocus
      Else
         mskDate(DATE_INDEX.END_DATE).SetFocus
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

Private Sub cmdOrg_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


   Call OnCmdOrgClick(mskOrgCode, txtOrgName)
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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not ValidateData Then GoTo BEFORE_EXIT
   Call A2_LstReceiptForSend
   Call ChkGrid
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
   
   m_CANCEL = False
   Me.Hide
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSelect_Click")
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
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   
   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"
   Call InitForm_Style(Me, True, True)
   
   
   Call SetUI
   
   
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


Private Sub ClearGrid()
On Error GoTo ErrHandle
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEx.Rebind
   End If
   cmdSelect.Enabled = False
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle
Dim ctrl As control
   
   For Each ctrl In Me.Controls
      Call ClearControlData(ctrl)
   Next ctrl
   Call ClearGrid
   Call SetDefaultCtrl
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub SetDefaultCtrl()
On Error GoTo ErrHandle
            
   cmdSelect.Enabled = False
   
   mskOrgCode.Text = Format_Org(gUser.org_fullcode)
   txtOrgName.Text = gUser.org_name
   mskOrgCode.tag = gUser.ORG_ID
      
   If Not gUser.IsOrgCenter Then
      mskOrgCode.Enabled = False
      cmdOrg.Enabled = False
   End If
   
   If mBudgetYear = "" Then
      txtBudgetYear.Text = gUser.Default_Budget_Year
   Else
      txtBudgetYear.Text = mBudgetYear
   End If
      
   txtDocTypeName.Text = mDocTypeName
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetDefaultCtrl")
   err.Raise gErrhandler.LastErrNo, "SetDefaultCtrl", gErrhandler.LastErrMsg
End Sub

Private Sub SetUI()
On Error GoTo ErrHandle
Dim i As Integer

   m_CANCEL = True
   
   Call initGrid
   cmdDate(DATE_INDEX.START_DATE).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(DATE_INDEX.END_DATE).Picture = LoadResPicture("CALENDAR", 0)
   
   i = 0
   
   Call SetCtrlProperty(mskOrgCode, i)
   Call SetCtrlProperty(cmdOrg, i)
   Call SetSmartTextBoxProperty(txtDocTypeName, i, True, , 250)
   Call SetSmartTextBoxProperty(txtBudgetYear, i, True, eNumberOnly, 4)
   Call SetSmartTextBoxProperty(txtRcpNo, i, , , 20)
   Call SetCtrlProperty(mskDate(DATE_INDEX.START_DATE), i)
   Call SetCtrlProperty(cmdDate(DATE_INDEX.START_DATE), i)
   Call SetCtrlProperty(mskDate(DATE_INDEX.END_DATE), i)
   Call SetCtrlProperty(cmdDate(DATE_INDEX.END_DATE), i)
   
   Call SetCtrlProperty(cmdSearch, i)
   Call SetCtrlProperty(cmdClear, i)
   Call SetCtrlProperty(grdData, i)
   Call SetCtrlProperty(cmdSelect, i)
   Call SetCtrlProperty(cmdExit, i)
   Call SetDefaultCtrl
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetUI")
   err.Raise gErrhandler.LastErrNo, "SetUI", gErrhandler.LastErrMsg
End Sub
'==================================== Button ====================================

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
   
   Set mCArray = Nothing
   Set mSelectArray = Nothing
   Set mCGridEx = Nothing
   Set mLock = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_Click()
On Error GoTo ErrHandle
   
   If grdData.Row < 1 Or mCArray.ItemCount <= 0 Then GoTo BEFORE_EXIT
   Call mCGridEx.RefreshRowIndex(grdData.Row)
   Call ChkGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_Click")
   err.Raise gErrhandler.LastErrNo, "grdData_Click", gErrhandler.LastErrMsg
End Sub

Private Sub mskDate_Change(Index As Integer)
   Call ClearGrid
End Sub

Private Sub mskDate_GotFocus(Index As Integer)
   Call SetHighLightMaskEdBox(mskDate(Index))
End Sub

Private Sub mskOrgCode_Change()
On Error GoTo ErrHandle
   
   mskOrgCode.tag = ""
   txtOrgName.Text = ""
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(mskOrgCode)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_GotFocus")
   err.Raise gErrhandler.LastErrNo, "mskOrgCode_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub mskOrgCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set mClsOrg = New clsOrg
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   Call GetOrg_Acc(mClsOrg, mskOrgCode)
   txtOrgName.Text = mClsOrg.org_name

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBudgetYear_Change()
On Error GoTo ErrHandle
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBudgetYear_Change")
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


Private Function AddVar(pSASD As Long) As Boolean
On Error GoTo ErrHandle

Dim i As Long
   
   If txtDocTypeName.Text = "" Then mRevenueTypeId = ""

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mskOrgCode.tag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", txtBudgetYear.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REVENUE_TYPE_ID", mRevenueTypeId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RCP_NO", txtRcpNo.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE_FR", DateDMY2YMD(mskDate(DATE_INDEX.START_DATE).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE_TO", DateDMY2YMD(mskDate(DATE_INDEX.END_DATE).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REC_COUNT", mSelectArray.ItemCount) Then GoTo BEFORE_EXIT
   For i = 1 To mSelectArray.ItemCount
      If Not SASDAddVar_Array(gSaSc, pSASD, "RCP_ID", mSelectArray(i, COL.RCP_ID), i - 1) Then GoTo BEFORE_EXIT
   Next i
   
   AddVar = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVar")
   err.Raise gErrhandler.LastErrNo, "AddVar", gErrhandler.LastErrMsg
End Function

Private Function A2_LstReceiptForSend() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim sData As String
   Dim i As Long
   Dim pCode As String
   Dim cls As clsPipeData
   Dim pdata() As String
   
   
   A2_LstReceiptForSend = False
   pSASD = gSaSc.SASDAlloc
   mCArray.Clear
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A2_LstReceiptForSend", pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   RowCount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))
   Set cls = New clsPipeData

   Call cls.Init(gSaSc, ColumnPipe, RowCount, COL.count, rcode)
   
   Call cls.SetValue(COL.RCP_DATE, "RCP_DATE")
   Call cls.SetValue(COL.RCP_NO, "RCP_NO")
   Call cls.SetValue(COL.RCP_DESC, "RCP_DESC")
   Call cls.SetValue(COL.RCP_REF_DOC, "REF_DOC_NO")
   Call cls.SetValue(COL.CHEQUE_NO, "CHEQUE_NO")
   Call cls.SetValue(COL.TRANS_DATE, "TRANS_DATE")
   Call cls.SetValue(COL.RCP_AMT, "RCP_AMT")
   Call cls.SetValue(COL.RCP_ID, "RCP_ID")
   Call cls.SetValue(COL.CHEQUE_ID, "CHEQUE_ID")
   Call cls.SetValue(COL.TRANS_FLAG, "TRANS_FLAG")
   Call cls.SetValue(COL.BANK_TRANSF_FLAG, "BANK_TRANSF_FLAG")
   Call cls.SetValue(COL.DUES_AMT, "DUES_AMT")
   Call cls.SetValue(COL.BOOK_BANK_TYPE, "BOOK_BANK_TYPE")
   Call cls.SetValue(COL.RENT_YYYYMM, "RENT_YYYYMM")
   Call cls.SetValue(COL.DOC_BUDGET_YEAR, "DOC_BUDGET_YEAR")
   Call cls.SetValue(COL.RCP_BUDGET_YEAR, "RCP_BUDGET_YEAR")
   
   For i = 0 To RowCount - 1
      ReDim pdata(0 To COL.count) As String
      pdata(COL.RCP_DATE) = ThaiDate(cls.GetValue(COL.RCP_DATE))
      pdata(COL.RCP_NO) = cls.GetValue(COL.RCP_NO)
      pdata(COL.RCP_DESC) = cls.GetValue(COL.RCP_DESC)
      pdata(COL.RCP_REF_DOC) = cls.GetValue(COL.RCP_REF_DOC)
      pdata(COL.CHEQUE_NO) = cls.GetValue(COL.CHEQUE_NO)
      pdata(COL.TRANS_DATE) = ThaiDate(cls.GetValue(COL.TRANS_DATE))
      pdata(COL.RCP_AMT) = Format_Money(cls.GetValue(COL.RCP_AMT))
      pdata(COL.RCP_ID) = cls.GetValue(COL.RCP_ID)
      pdata(COL.CHEQUE_ID) = cls.GetValue(COL.CHEQUE_ID)
      pdata(COL.TRANS_FLAG) = cls.GetValue(COL.TRANS_FLAG)
      pdata(COL.BANK_TRANSF_FLAG) = cls.GetValue(COL.BANK_TRANSF_FLAG)
      pdata(COL.DUES_AMT) = cls.GetValue(COL.DUES_AMT)
      pdata(COL.BOOK_BANK_TYPE) = cls.GetValue(COL.BOOK_BANK_TYPE)
      pdata(COL.RENT_YYYYMM) = cls.GetValue(COL.RENT_YYYYMM)
      pdata(COL.DOC_BUDGET_YEAR) = cls.GetValue(COL.DOC_BUDGET_YEAR)
      pdata(COL.RCP_BUDGET_YEAR) = cls.GetValue(COL.RCP_BUDGET_YEAR)
      
      mCArray.Add pdata
   Next i
   
   
   A2_LstReceiptForSend = True
BEFORE_EXIT:
   mCGridEx.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_LstReceiptForSend")
   err.Raise gErrhandler.LastErrNo, "A2_LstReceiptForSend", gErrhandler.LastErrMsg
End Function



Private Sub ChkGrid()
On Error GoTo ErrHandle
   Dim i As Long
   Dim count As Long
   
   
   For i = 1 To mCArray.ItemCount
      If val(mCArray(i, COL.CHK)) <> 0 Then
         cmdSelect.Enabled = True
         GoTo BEFORE_EXIT
      End If
   Next i
   
   cmdSelect.Enabled = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChkGrid")
   err.Raise gErrhandler.LastErrNo, "ChkGrid", gErrhandler.LastErrMsg
End Sub
