VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS306_6 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "ข้อมูลใบเสร็จรับเงิน [ACCS306_6]"
   ClientHeight    =   6105
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   8025
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6105
   ScaleWidth      =   8025
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   6780
      TabIndex        =   14
      Top             =   5700
      Width           =   1215
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   30
      TabIndex        =   13
      Top             =   5700
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1905
      Left            =   30
      TabIndex        =   15
      Top             =   60
      Width           =   7965
      Begin EMS.SmartTextBox txtRcpAmt 
         Height          =   315
         Index           =   1
         Left            =   3810
         TabIndex        =   9
         Top             =   1440
         Width           =   1605
         _ExtentX        =   2831
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   2
         MaxLength       =   16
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
      Begin EMS.SmartTextBox txtRcpAmt 
         Height          =   315
         Index           =   0
         Left            =   1560
         TabIndex        =   8
         Top             =   1440
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   2
         MaxLength       =   16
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
      Begin VB.CommandButton cmdCalenReq 
         Height          =   315
         Index           =   0
         Left            =   2715
         Picture         =   "frmACCS306_6.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   5
         Top             =   1050
         Width           =   375
      End
      Begin VB.CommandButton cmdCalenReq 
         Height          =   315
         Index           =   1
         Left            =   4995
         Picture         =   "frmACCS306_6.frx":0700
         Style           =   1  'Graphical
         TabIndex        =   7
         Top             =   1050
         Width           =   375
      End
      Begin EMS.SmartTextBox txtRcpNo 
         Height          =   315
         Left            =   1560
         TabIndex        =   3
         Top             =   670
         Width           =   2085
         _ExtentX        =   3678
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxLength       =   15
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
         Left            =   2730
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   300
         Width           =   3645
         _ExtentX        =   6429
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
      Begin VB.CommandButton cmdFind 
         Caption         =   "..."
         Height          =   315
         Left            =   2325
         TabIndex        =   1
         TabStop         =   0   'False
         Top             =   300
         Width           =   375
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   375
         Left            =   6570
         TabIndex        =   10
         Top             =   210
         Width           =   1215
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   375
         Left            =   6570
         TabIndex        =   11
         Top             =   690
         Width           =   1215
      End
      Begin MSMask.MaskEdBox mskOrg 
         Height          =   315
         Left            =   1560
         TabIndex        =   0
         Top             =   300
         Width           =   720
         _ExtentX        =   1270
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         BackColor       =   16777215
         Enabled         =   0   'False
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   0
         Left            =   1560
         TabIndex        =   4
         Top             =   1050
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   1
         Left            =   3810
         TabIndex        =   6
         Top             =   1050
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3390
         TabIndex        =   21
         Top             =   1500
         Width           =   300
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "จำนวนเงิน"
         Height          =   225
         Left            =   180
         TabIndex        =   20
         Top             =   1485
         Width           =   1305
      End
      Begin VB.Label lblPVDate 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ใบเสร็จรับเงิน"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   -165
         TabIndex        =   19
         Top             =   1110
         Width           =   1650
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3390
         TabIndex        =   18
         Top             =   1110
         Width           =   300
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่ใบเสร็จรับเงิน"
         Height          =   195
         Left            =   60
         TabIndex        =   17
         Top             =   730
         Width           =   1425
      End
      Begin VB.Label lblOrg 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "หน่วยงาน"
         ForeColor       =   &H00FF0000&
         Height          =   330
         Left            =   765
         TabIndex        =   16
         Top             =   345
         Width           =   720
      End
   End
   Begin GridEX20.GridEX grdData 
      Height          =   3675
      Left            =   30
      TabIndex        =   12
      Top             =   1980
      Width           =   7965
      _ExtentX        =   14049
      _ExtentY        =   6482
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
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmACCS306_6.frx":0E00
      FormatStyle(2)  =   "frmACCS306_6.frx":0F5C
      FormatStyle(3)  =   "frmACCS306_6.frx":100C
      FormatStyle(4)  =   "frmACCS306_6.frx":10C0
      FormatStyle(5)  =   "frmACCS306_6.frx":1198
      FormatStyle(6)  =   "frmACCS306_6.frx":1250
      ImageCount      =   0
      PrinterProperties=   "frmACCS306_6.frx":1330
   End
End
Attribute VB_Name = "frmACCS306_6"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS306_6"
Private Const SCREEN_ID = "ACCS306_6"
Private Const TITLE_NAME = "ข้อมูลใบเสร็จรับเงิน"
Private CountAct As Long
Private mClsOrg As clsOrg

Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Dim blnEOF As Boolean
Dim m_CANCEL As Boolean
Private mSelRcpId As String
Private mBookBankType As String
Private mBookBankId As String
Private mBookBankName As String
Private mORG_ID As String
Private mRcpId As String
Private mRcpDate As String
Private mRcpNo As String
Private mRcpAmt As String
Private mBudgetYear As String

Private sCode As String

Private Enum COL
   C_RCP_ID = 0
   C_RCP_NO
   C_RCP_DATE
   C_DISPENSER_NAME
   C_RCP_AMT
   C_BUDGET_YEAR
   C_BOOK_BANK_ID
   C_BOOK_BANK_TYPE
   C_BOOK_BANK_NAME
   C_COUNT
End Enum

Public Property Get BookBankType() As String
   BookBankType = mBookBankType
End Property

Public Property Get BookBankId() As String
   BookBankId = mBookBankId
End Property

Public Property Get BookBankName() As String
   BookBankName = mBookBankName
End Property

Public Property Get RcpId() As String
   RcpId = mRcpId
End Property

Public Property Get RcpDate() As String
   RcpDate = mRcpDate
End Property

Public Property Get RcpNo() As String
   RcpNo = mRcpNo
End Property

Public Property Get RcpAmt() As String
   RcpAmt = mRcpAmt
End Property

Public Property Get budgetYear() As String
   budgetYear = mBudgetYear
End Property

Public Property Get SelectCancel() As Boolean
   SelectCancel = m_CANCEL
End Property

Public Property Let SelRcpId(val As String)
   mSelRcpId = val
End Property

Private Sub cmdCalenReq_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClickCalendar(mskDate(Index))
   If Not mLock Is Nothing Then mLock.UnlockUI
   If mskDate(Index).Enabled Then mskDate(Index).SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCalenReq_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClearField

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   m_CANCEL = True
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
      Set mClsOrg = New clsOrg
      Call OnCmdOrgClick(mskOrg, txtOrgName, mClsOrg)
      mORG_ID = mClsOrg.ORG_ID
End Sub

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle

   If mCArray.ItemCount > 0 Then
      mRcpId = mCArray(grdData.row, COL.C_RCP_ID)
      mRcpNo = mCArray(grdData.row, COL.C_RCP_NO)
      mRcpDate = mCArray(grdData.row, COL.C_RCP_DATE)
      mRcpAmt = mCArray(grdData.row, COL.C_RCP_AMT)
      mBudgetYear = mCArray(grdData.row, COL.C_BUDGET_YEAR)
      mBookBankId = mCArray(grdData.row, COL.C_BOOK_BANK_ID)
      mBookBankType = mCArray(grdData.row, COL.C_BOOK_BANK_TYPE)
      mBookBankName = mCArray(grdData.row, COL.C_BOOK_BANK_NAME)
      m_CANCEL = False
      Call DoExit
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSelect_Click")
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
   
   If Not LoadData Then
      Call ClearData
      Call ClearGrid
      cmdSelect.Enabled = False
   Else
      cmdSelect.Enabled = True
      Call ClearData
   End If

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Dim i As Integer

   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   mORG_ID = gUser.ORG_ID
   Me.tag = SCREEN_ID

   Call InitForm_Style(Me, True, True)
   Call initGrid

   For i = 0 To cmdCalenReq.count - 1
      cmdCalenReq(i).Picture = LoadResPicture("CALENDAR", 0)
   Next i
   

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

'If mCArray.ItemCount > 0 And mRcpId <> "" Then
'      m_CANCEL = False
'Else
'   m_CANCEL = True
'End If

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
Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสอ้างอิงใบเสร็จ", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ใบเสร็จรับเงิน", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบเสร็จรับเงิน", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รับเงินมาจาก", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสอ้างอิงสมุดบัญชีเงินฝาก", 0, jgexAlignCenter, , , False)
   m_TotalWidth = 18
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   Call mCArray.Init(COL.C_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   
   mskOrg.Text = Format_Org(gUser.ORG_FULLCODE, True)
   txtOrgName.Text = gUser.ORG_NAME
   mskOrg.Enabled = False
   cmdFind.Enabled = False
   cmdSelect.Enabled = False
   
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
Dim rowCount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim pCode As String
Dim pMsg As String
Dim cls As clsPipeData
Dim sRcpDateFr As String
Dim sRcpDateTo As String

   LoadData = False
   If mCArray.ItemCount > 0 Then: mCArray.Clear

   'Validate
   If Not ValidateData Then GoTo BEFORE_EXIT
   'get data

   If Len(Trim$(txtRcpAmt(0).Text)) > 0 And Len(Trim$(txtRcpAmt(1).Text)) = 0 Then
      txtRcpAmt(1).Text = txtRcpAmt(0).Text
   End If

   sRcpDateFr = DateDMY2YMD(mskDate(0).Text)
   sRcpDateTo = DateDMY2YMD(mskDate(1).Text)
   If Len(sRcpDateTo) = 0 And Len(sRcpDateFr) > 0 Then
      sRcpDateTo = sRcpDateFr
      mskDate(1).Text = mskDate(0).Text
   End If
  

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mORG_ID) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RCP_NO", Trim$(txtRcpNo.Text)) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RCP_DATE_FR", sRcpDateFr) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RCP_DATE_TO", sRcpDateTo) Then: GoTo BEFORE_EXIT
   If Len(Trim$(txtRcpAmt(0).Text)) > 0 Then
      If Not SASDAddVar(gSaSc, pSASD, "RCP_AMT_FR", Unformat_Money(txtRcpAmt(0).Text)) Then: GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "RCP_AMT_TO", Unformat_Money(txtRcpAmt(1).Text)) Then: GoTo BEFORE_EXIT
   End If
   If Not CallService(gSaSc, "A3_SrhTfReceipt", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then: GoTo BEFORE_EXIT

   rowCount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))

   Set cls = New clsPipeData

   If Not cls.Init(gSaSc, ColumnPipe, rowCount, COL.C_COUNT, rcode) Then GoTo BEFORE_EXIT

   ReDim pData(COL.C_COUNT - 1) As String

   Call cls.SetValue(COL.C_RCP_ID, "RCP_ID")
   Call cls.SetValue(COL.C_RCP_NO, "RCP_NO")
   Call cls.SetValue(COL.C_RCP_DATE, "RCP_DATE")
   Call cls.SetValue(COL.C_DISPENSER_NAME, "DISPENSER_NAME")
   Call cls.SetValue(COL.C_RCP_AMT, "RCP_AMT")
   Call cls.SetValue(COL.C_BUDGET_YEAR, "BUDGET_YEAR")
   Call cls.SetValue(COL.C_BOOK_BANK_ID, "BOOK_BANK_ID")
   Call cls.SetValue(COL.C_BOOK_BANK_TYPE, "BOOK_BANK_TYPE")
   Call cls.SetValue(COL.C_BOOK_BANK_NAME, "BOOK_BANK_NAME")
   
   For i = 0 To rowCount - 1
      pData(COL.C_RCP_ID) = cls.GetValue(COL.C_RCP_ID)
      pData(COL.C_RCP_NO) = cls.GetValue(COL.C_RCP_NO)
      pData(COL.C_RCP_DATE) = ThaiDate(cls.GetValue(COL.C_RCP_DATE))
      pData(COL.C_DISPENSER_NAME) = cls.GetValue(COL.C_DISPENSER_NAME)
      pData(COL.C_RCP_AMT) = Format_Money(cls.GetValue(COL.C_RCP_AMT))
      pData(COL.C_BUDGET_YEAR) = cls.GetValue(COL.C_BUDGET_YEAR)
      pData(COL.C_BOOK_BANK_ID) = cls.GetValue(COL.C_BOOK_BANK_ID)
      pData(COL.C_BOOK_BANK_TYPE) = cls.GetValue(COL.C_BOOK_BANK_TYPE)
      pData(COL.C_BOOK_BANK_NAME) = cls.GetValue(COL.C_BOOK_BANK_NAME)
      
      mCArray.Add pData
   Next i
   
   LoadData = True

BEFORE_EXIT:
   mCGridEx.Rebind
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
   Set mCGridEx = Nothing
   Set mCArray = Nothing
   Set frmACCS306_6 = Nothing
   mSelRcpId = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_DblClick()
On Error GoTo ErrHandle
   
   If mCArray.ItemCount > 0 Then
      mRcpId = mCArray(grdData.row, COL.C_RCP_ID)
      mRcpNo = mCArray(grdData.row, COL.C_RCP_NO)
      mRcpDate = mCArray(grdData.row, COL.C_RCP_DATE)
      mRcpAmt = mCArray(grdData.row, COL.C_RCP_AMT)
      mBudgetYear = mCArray(grdData.row, COL.C_BUDGET_YEAR)
      mBookBankId = mCArray(grdData.row, COL.C_BOOK_BANK_ID)
      mBookBankType = mCArray(grdData.row, COL.C_BOOK_BANK_TYPE)
      mBookBankName = mCArray(grdData.row, COL.C_BOOK_BANK_NAME)
      m_CANCEL = False
      Call DoExit
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control

            
   For Each obj In Me
       If (TypeOf obj Is SmartTextBox) Then
          If Not obj Is txtOrgName Then obj.Text = ""
       End If
       If (TypeOf obj Is MaskEdBox) Then
          If Not obj Is mskOrg Then obj.Text = ClearMskEd(obj)
       End If
   Next obj

   Call ClearGrid
   Call ClearData
   cmdSelect.Enabled = False

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   Dim sOrgName As String
   Dim enErrType As Enum_ErrorType

   ValidateData = False
   sCode = ""
   
   'เงื่อนไขหน่วยงาน
   If Trim$(mskOrg.Text) = gConstOrgFormat Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblOrg.Caption, "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If mskOrg.Visible And mskOrg.Enabled Then mskOrg.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Trim$(mskOrg.Text) = gConstOrgFormat Then
      If GetOrg_Acc(mClsOrg, mskOrg) Then
         txtOrgName.Text = mClsOrg.ORG_NAME
         mskOrg.Text = mClsOrg.ORG_FULLCODE
      Else
         GoTo BEFORE_EXIT
      End If
   End If
   
   'เงื่อนไขวันที่ใบเสร็จ
   If Not AccValidate_Date_FromTo_Ex(mskDate(0), mskDate(1), "วันที่ใบเสร็จรับเงิน (จาก)", "วันที่ใบเสร็จรับเงิน (ถึง)", enErrType) Then
      mLock.UnlockUI
      Select Case enErrType
         Case ERR_TYPE_FROM
            If mskDate(0).Enabled And mskDate(0).Visible Then
               mskDate(0).SetFocus
            End If
         Case ERR_TYPE_TO
            If mskDate(1).Enabled And mskDate(1).Visible Then
               mskDate(1).SetFocus
            End If
      End Select
      GoTo BEFORE_EXIT
   End If

   If Not AccValidate_String_FromTo(txtRcpAmt(0).Text, txtRcpAmt(1).Text, "จำนวนเงิน (จาก)", "จำนวนเงิน (ถึง)", False) Then
      mLock.UnlockUI
      If txtRcpAmt(0).Enabled Then: txtRcpAmt(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Sub ClearData()
      mRcpId = ""
      mRcpNo = ""
      mRcpDate = ""
      mRcpAmt = ""
      mBudgetYear = ""
      mBookBankId = ""
      mBookBankType = ""
      mBookBankName = ""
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

Private Sub mskOrg_Change()
On Error GoTo ErrHandle
   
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
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SetHighLightMaskEdBox(mskOrg)

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_KeyDown(KeyCode As Integer, Shift As Integer)
 On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim clsOrg As clsOrg
   
   Set clsOrg = New clsOrg
   
   If KeyCode = 13 Then
      If mskOrg.Text = gConstOrgFormat Then
         GoTo BEFORE_EXIT
      End If
      
      If Not Validate_Org(mskOrg, , lblOrg.Caption) Then mLock.UnlockUI: mskOrg.SetFocus: GoTo BEFORE_EXIT
      If Not GetOrg_Acc(clsOrg, mskOrg) Then Call ClearData:      GoTo BEFORE_EXIT
      mskOrg.Text = clsOrg.ORG_FULLCODE
      txtOrgName.Text = clsOrg.ORG_NAME
      
   Else
      
   Call ClearGrid
   txtOrgName.Text = ""
         
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtHiglight_GotFocus(txtbx As SmartTextBox)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SetHighLightTextBox(txtbx)

   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtHiglight_GotFocus")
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

   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearGrid()
      
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEx.Rebind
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

