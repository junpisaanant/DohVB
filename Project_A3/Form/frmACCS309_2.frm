VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS309_2 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ข้อมูลใบเสร็จ [ACCS309_2]"
   ClientHeight    =   6390
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   9450
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6390
   ScaleWidth      =   9450
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   30
      TabIndex        =   13
      Top             =   5940
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   8070
      TabIndex        =   14
      Top             =   5940
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   2025
      Left            =   30
      TabIndex        =   15
      Top             =   30
      Width           =   9380
      Begin VB.ComboBox cboBailType 
         Height          =   315
         Left            =   1770
         Style           =   2  'Dropdown List
         TabIndex        =   3
         Top             =   690
         Width           =   5235
      End
      Begin VB.CommandButton cmdFind 
         Caption         =   "..."
         Enabled         =   0   'False
         Height          =   315
         Left            =   2550
         TabIndex        =   1
         Top             =   270
         Width           =   375
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   375
         Left            =   7740
         TabIndex        =   11
         Top             =   690
         Width           =   1335
      End
      Begin VB.CommandButton cmdCalen 
         Height          =   315
         Left            =   2970
         Style           =   1  'Graphical
         TabIndex        =   5
         Top             =   1110
         Width           =   375
      End
      Begin VB.CommandButton cmdCalento 
         Height          =   315
         Left            =   5010
         Style           =   1  'Graphical
         TabIndex        =   7
         Top             =   1110
         Width           =   375
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   375
         Left            =   7740
         TabIndex        =   10
         Top             =   285
         Width           =   1335
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   0
         Left            =   1785
         TabIndex        =   4
         Top             =   1110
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
         Left            =   3825
         TabIndex        =   6
         Top             =   1110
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
         Left            =   2970
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   285
         Width           =   4020
         _ExtentX        =   7091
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
         Text            =   "สำนักเครื่องกลและสื่อสาร"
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
         Left            =   1785
         TabIndex        =   0
         Top             =   285
         Width           =   720
         _ExtentX        =   1270
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         Enabled         =   0   'False
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtReceiptNo 
         Height          =   315
         Index           =   0
         Left            =   1785
         TabIndex        =   8
         Top             =   1500
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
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
      Begin EMS.SmartTextBox txtReceiptNo 
         Height          =   315
         Index           =   1
         Left            =   3825
         TabIndex        =   9
         Top             =   1500
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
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
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3420
         TabIndex        =   21
         Top             =   1560
         Width           =   285
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ใบเสร็จ"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   165
         TabIndex        =   20
         Top             =   1170
         Width           =   1500
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   330
         Left            =   3285
         TabIndex        =   19
         Top             =   1170
         Width           =   420
      End
      Begin VB.Label lblOrg 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "หน่วยงาน"
         ForeColor       =   &H00FF0000&
         Height          =   330
         Left            =   945
         TabIndex        =   18
         Top             =   330
         Width           =   720
      End
      Begin VB.Label lblBailType 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ประเภทรายรับ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   210
         TabIndex        =   17
         Top             =   720
         Width           =   1455
      End
      Begin VB.Label lblReceiptNo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่ใบเสร็จ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   270
         TabIndex        =   16
         Top             =   1560
         Width           =   1395
      End
   End
   Begin GridEX20.GridEX grdData 
      Height          =   3780
      Left            =   30
      TabIndex        =   12
      Top             =   2100
      Width           =   9375
      _ExtentX        =   16536
      _ExtentY        =   6668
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
      FormatStyle(1)  =   "frmACCS309_2.frx":0000
      FormatStyle(2)  =   "frmACCS309_2.frx":015C
      FormatStyle(3)  =   "frmACCS309_2.frx":020C
      FormatStyle(4)  =   "frmACCS309_2.frx":02C0
      FormatStyle(5)  =   "frmACCS309_2.frx":0398
      FormatStyle(6)  =   "frmACCS309_2.frx":0450
      FormatStyle(7)  =   "frmACCS309_2.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmACCS309_2.frx":0550
   End
End
Attribute VB_Name = "frmACCS309_2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS309_2"
Private Const SCREEN_ID = "ACCS309_2"
Private Const TITLE_NAME = "ข้อมูลใบเสร็จ"

Private Const BAIL_TYPE_NAME_EQ As String = "หลักประกันสู้ราคาขายทอดตลาดเครื่องจักร"
Private Const BAIL_TYPE_NAME_PT As String = "หลักประกันสู้ราคาขายทอดตลาดพัสดุชำรุด"
Private Const BAIL_TYPE_NAME_CE As String = "หลักประกันสู้ราคาขายทอดตลาดครุภัณฑ์สำนักงาน"
Private Const BAIL_TYPE_NAME_SV As String = "หลักประกันสู้ราคาขายทอดตลาดครุภัณฑ์สำรวจ"
Private Const BAIL_TYPE_NAME_CB As String = "หลักประกันสู้ราคาขายทอดตลาดอาคาร/สำนักงาน"
Private Const BAIL_TYPE_NAME_AT As String = "ประกันสัญญาอื่นๆ"
Private Const BAIL_TYPE_NAME_EM As String = "ประกันสัญญาลูกจ้าง"
Private Const BAIL_TYPE_NAME_BR As String = "เงินยืมทดรองจ่าย"
'Private Const BAIL_TYPE_NAME_TM As String = "คืนเงินค่าจ้าง"

Private Const BAIL_TYPE_CODE_EQ As String = "EQ"
Private Const BAIL_TYPE_CODE_PT As String = "PT"
Private Const BAIL_TYPE_CODE_CE As String = "CE"
Private Const BAIL_TYPE_CODE_CB As String = "CB"
Private Const BAIL_TYPE_CODE_SV As String = "SV"
Private Const BAIL_TYPE_CODE_AT As String = "AT"
Private Const BAIL_TYPE_CODE_EM As String = "EM"
Private Const BAIL_TYPE_CODE_BR As String = "BR"
'Private Const BAIL_TYPE_CODE_TM As String = "TM"

Private Const INDEX_FROM As Integer = 0
Private Const INDEX_TO As Integer = 1

Private Enum COL
   REVENUE_TYPE_NAME = 0
   RCP_DATE
   RCP_NO
   PAY_TYPE_DESC
   RCP_AMT
   RV_CHEQUE_NO
   RCP_ID
   REVENUE_TYPE_ID
   PAY_TYPE
   RV_CHEQUE_ID
   RV_CHEQUE_BRANCH
   RV_CHEQUE_DATE
   RV_BANK_NAME
   PAYEE_NAME
   DPS_BOOK_BANK_ID
   DPS_BOOK_BANK_NO
   DPS_BOOK_BANK_NAME
   DPS_SEQ_NO
   Remark
   count
End Enum

Private CountAct As Long
Private sOrgCode As String
Private sOrgName As String
Private sOrgId As String
Private iMode As Enum_ScrMode
Private mClsOrg As New clsOrg

Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private engine As String
Dim blnEOF As Boolean
Private m_Cancel As Boolean

Private mRcpId As String
Private mRcpNo As String
Private mRcpDate As String
Private mRcpAmt As Double
Private mPayType As String
Private mRvChequeId As String
Private mRvChequeNo As String
Private mRvChequeDate As String
Private mRvChequeBranch As String
Private mBankName As String
Private mPayeeName As String
Private mSelected As Boolean
Private mRevenueTypeId As String
Private mDpsBookBankId As String
Private mDpsBookBankNo As String
Private mDpsBookBankName As String
Private mDpsSeqNo As String
Private mRemark As String

Public Property Get P_CANCEL() As Boolean
   P_CANCEL = m_Cancel
End Property

Public Property Get P_SELECTED() As String
   P_SELECTED = mSelected
End Property

Public Property Get P_RCP_ID() As String
   P_RCP_ID = mRcpId
End Property

Public Property Get P_RCP_DATE() As String
   P_RCP_DATE = mRcpDate
End Property

Public Property Get P_RCP_NO() As String
   P_RCP_NO = mRcpNo
End Property

Public Property Get P_RCP_AMT() As Double
   P_RCP_AMT = mRcpAmt
End Property

Public Property Get P_PAY_TYPE() As String
   P_PAY_TYPE = mPayType
End Property

Public Property Get P_RV_CHEQUE_ID() As String
   P_RV_CHEQUE_ID = mRvChequeId
End Property

Public Property Get P_RV_CHEQUE_NO() As String
   P_RV_CHEQUE_NO = mRvChequeNo
End Property

Public Property Get P_RV_CHEQUE_DATE() As String
   P_RV_CHEQUE_DATE = mRvChequeDate
End Property

Public Property Get P_RV_CHEQUE_BRANCH() As String
   P_RV_CHEQUE_BRANCH = mRvChequeBranch
End Property

Public Property Get P_BANK_NAME() As String
   P_BANK_NAME = mBankName
End Property

Public Property Get P_PAYEE_NAME() As String
   P_PAYEE_NAME = mPayeeName
End Property

Public Property Get P_DPS_BOOK_BANK_ID() As String
   P_DPS_BOOK_BANK_ID = mDpsBookBankId
End Property

Public Property Get P_DPS_BOOK_BANK_NO() As String
   P_DPS_BOOK_BANK_NO = mDpsBookBankNo
End Property

Public Property Get P_DPS_BOOK_BANK_NAME() As String
   P_DPS_BOOK_BANK_NAME = mDpsBookBankName
End Property

Public Property Get P_DPS_SEQ_NO() As String
   P_DPS_SEQ_NO = mDpsSeqNo
End Property

Public Property Get P_REMARK() As String
   P_REMARK = mRemark
End Property

Public Property Let pRevenueTypeId(sVal As String)
   mRevenueTypeId = sVal
End Property

Private Sub cboBailType_Change()
   ClearGrid
End Sub

Private Sub cboBailType_Click()
   ClearGrid
End Sub

Private Sub cmdCalen_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
Call ClickCalendar(mskDate(INDEX_FROM))
If Not mLock Is Nothing Then mLock.UnlockUI
If mskDate(INDEX_FROM).Enabled Then mskDate(INDEX_FROM).SetFocus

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

Private Sub cmdCalento_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
Call ClickCalendar(mskDate(INDEX_TO))
If Not mLock Is Nothing Then mLock.UnlockUI
If mskDate(INDEX_FROM).Enabled Then mskDate(INDEX_FROM).SetFocus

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

Private Sub cmdClear_Click()
   ClearGrid
   ClearParam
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

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub DoSelect()
      If mCArray.ItemCount <= 0 Then Exit Sub
      mRcpId = mCArray(grdData.Row, COL.RCP_ID)
      mRcpNo = mCArray(grdData.Row, COL.RCP_NO)
      mRcpDate = mCArray(grdData.Row, COL.RCP_DATE)
      mRcpAmt = val(Unformat_Money(mCArray(grdData.Row, COL.RCP_AMT)))
      mPayType = mCArray(grdData.Row, COL.PAY_TYPE)
      mRvChequeId = mCArray(grdData.Row, COL.RV_CHEQUE_ID)
      mRvChequeNo = mCArray(grdData.Row, COL.RV_CHEQUE_NO)
      mRvChequeDate = mCArray(grdData.Row, COL.RV_CHEQUE_DATE)
      mRvChequeBranch = mCArray(grdData.Row, COL.RV_CHEQUE_BRANCH)
      mBankName = mCArray(grdData.Row, COL.RV_BANK_NAME)
      mPayeeName = mCArray(grdData.Row, COL.PAYEE_NAME)
      mDpsBookBankId = mCArray(grdData.Row, COL.DPS_BOOK_BANK_ID)
      mDpsBookBankNo = mCArray(grdData.Row, COL.DPS_BOOK_BANK_NO)
      mDpsBookBankName = mCArray(grdData.Row, COL.DPS_BOOK_BANK_NAME)
      mDpsSeqNo = mCArray(grdData.Row, COL.DPS_SEQ_NO)
      mRemark = mCArray(grdData.Row, COL.Remark)
      m_Cancel = False
End Sub

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then Exit Sub
   
   If Not ValidateData Then
      GoTo BEFORE_EXIT
   End If
   
   If Not LoadData Then
      ClearGrid
      GoTo BEFORE_EXIT
   End If
   
   grdData.Enabled = True
   cmdSelect.Enabled = True
   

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

   DoSelect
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
   Me.tag = SCREEN_ID
   Call InitForm_Style(Me, True, True)
   Call initGrid
   Call initComboBailType
   
   mskOrg.Text = Format_Org(gUser.ORG_FULLCODE)
   txtOrgName.Text = gUser.ORG_NAME
   cmdFind.Enabled = False
   cmdCalen.Picture = LoadResPicture("CALENDAR", 0)
   cmdCalento.Picture = LoadResPicture("CALENDAR", 0)
   cmdSelect.Enabled = False
   grdData.Enabled = False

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

Private Sub ClearGrid()
   mCArray.Clear
   mCGridEX.Rebind
   cmdSelect.Enabled = False
   grdData.Enabled = False
End Sub

Private Sub ClearParam()
   Dim obj As control
   Dim i As Integer
   
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         If obj.name <> "txtOrgName" Then
            obj.Text = ""
         End If
      ElseIf TypeOf obj Is MaskEdBox Then
         If obj.name <> "mskOrg" Then
            obj.Text = ClearMskEd(obj)
            obj.tag = ""
         End If
      ElseIf TypeOf obj Is ComboBox Then
         obj.Text = ALL_NAME
         obj.listindex = -1
      End If
   Next
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray
m_TotalWidth = 23
   Call Grid_Init_Default(grdData, True, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทรายรับ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ใบเสร็จ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบเสร็จ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชำระด้วย", 8, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เช็ค", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสอ้างอิงสมุดบัญชีที่รับเงินดอกเบี้ย", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่บัญชีเงินที่รับเงินดอกเบี้ย", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อบัญชีที่รับเงินดอกเบี้ย", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ดอกเบี้ยงวดที่", 0, jgexAlignCenter, , , False)
   
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)

   Call mCArray.Init(COL.count)
   Call mCGridEX.InitObject(grdData, mCArray, , False)

   grdData.Columns(1).Width = 1875
   grdData.Columns(2).Width = 1260
   grdData.Columns(3).Width = 1845
   grdData.Columns(4).Width = 1185
   grdData.Columns(5).Width = 1305
   grdData.Columns(6).Width = 1290
   
   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function initComboBailType() As Boolean
On Error GoTo ErrHandle
   initComboBailType = True
   
   Call cboBailType.AddItem(BAIL_TYPE_NAME_EQ)
   Call cboBailType.AddItem(BAIL_TYPE_NAME_PT)
   Call cboBailType.AddItem(BAIL_TYPE_NAME_CE)
   Call cboBailType.AddItem(BAIL_TYPE_NAME_CB)
   Call cboBailType.AddItem(BAIL_TYPE_NAME_SV)
   Call cboBailType.AddItem(BAIL_TYPE_NAME_AT)
   Call cboBailType.AddItem(BAIL_TYPE_NAME_EM)
   Call cboBailType.AddItem(BAIL_TYPE_NAME_BR)
   If mRevenueTypeId = "14" Then
      Call cboBailType.AddItem("ดอกเบั้ยเงินฝากธนาคาร")
   End If
   Call cboBailType.AddItem(ALL_NAME)
   cboBailType.listindex = -1
   If mRevenueTypeId = "14" Then
      cboBailType.Text = "ดอกเบั้ยเงินฝากธนาคาร"
      cboBailType.Enabled = False
   Else
      cboBailType.Text = ALL_NAME
      cboBailType.Enabled = True
   End If
   
   initComboBailType = False
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initComboBailType")
   Err.Raise gErrhandler.LastErrNo, "LoadComboCategory", gErrhandler.LastErrMsg
End Function

Private Function getComboBailTypeValue() As String
On Error GoTo ErrHandle
   Dim s As String
   
   s = ""
   If cboBailType.Text = BAIL_TYPE_NAME_EQ Then
      s = BAIL_TYPE_CODE_EQ
   ElseIf cboBailType.Text = BAIL_TYPE_NAME_PT Then
      s = BAIL_TYPE_CODE_PT
   ElseIf cboBailType.Text = BAIL_TYPE_NAME_CE Then
      s = BAIL_TYPE_CODE_CE
   ElseIf cboBailType.Text = BAIL_TYPE_NAME_CB Then
      s = BAIL_TYPE_CODE_CB
   ElseIf cboBailType.Text = BAIL_TYPE_NAME_SV Then
      s = BAIL_TYPE_CODE_SV
   ElseIf cboBailType.Text = BAIL_TYPE_NAME_AT Then
      s = BAIL_TYPE_CODE_AT
   ElseIf cboBailType.Text = BAIL_TYPE_NAME_EM Then
      s = BAIL_TYPE_CODE_EM
   ElseIf cboBailType.Text = BAIL_TYPE_NAME_BR Then
      s = BAIL_TYPE_CODE_BR
   ElseIf mRevenueTypeId = "14" Then
      s = "DI"
   End If
   getComboBailTypeValue = s
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "getComboBailTypeValue")
   Err.Raise gErrhandler.LastErrNo, "LoadComboCategory", gErrhandler.LastErrMsg
End Function

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim pData() As String
Dim retCode As String
Dim i As Long
Dim pCode As String
Dim pMsg As String
Dim cls As clsPipeData
Dim bailType As String

   LoadData = False
   
   sOrgId = gUser.ORG_ID
   
   bailType = getComboBailTypeValue
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "OUTPUT_OPTION", "P") Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", sOrgId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BAIL_TYPE", bailType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REVENUE_TYPE_ID", mRevenueTypeId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RCP_DATE_FROM", DateDMY2YMD(mskDate(INDEX_FROM).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RCP_DATE_TO", DateDMY2YMD(mskDate(INDEX_TO).Text)) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "RCP_NO_FROM", Trim$(txtReceiptNo(INDEX_FROM).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RCP_NO_TO", Trim$(txtReceiptNo(INDEX_TO).Text)) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, "A3_LstReceiptForBankTrans", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT


   Rowcount = val(SASDGetValue(gSaSc, rcode, row_count))

   Set cls = New clsPipeData
   Call cls.Init(gSaSc, ColumnPipe, Rowcount, COL.count, rcode)
   Call cls.SetValue(COL.RCP_ID, "RCP_ID")
   Call cls.SetValue(COL.RCP_NO, "RCP_NO")
   Call cls.SetValue(COL.RCP_DATE, "RCP_DATE")
   Call cls.SetValue(COL.REVENUE_TYPE_ID, "REVENUE_TYPE_ID")
   Call cls.SetValue(COL.REVENUE_TYPE_NAME, "REVENUE_TYPE_NAME")
   Call cls.SetValue(COL.RCP_AMT, "RCP_AMT")
   Call cls.SetValue(COL.PAY_TYPE, "PAY_TYPE")
   Call cls.SetValue(COL.RV_CHEQUE_ID, "RV_CHEQUE_ID")
   Call cls.SetValue(COL.RV_CHEQUE_NO, "RV_CHEQUE_NO")
   Call cls.SetValue(COL.RV_CHEQUE_BRANCH, "RV_CHEQUE_BRANCH")
   Call cls.SetValue(COL.RV_CHEQUE_DATE, "RV_CHEQUE_DATE")
   Call cls.SetValue(COL.RV_BANK_NAME, "BANK_NAME")
   Call cls.SetValue(COL.PAYEE_NAME, "PAYEE_NAME")
   Call cls.SetValue(COL.DPS_BOOK_BANK_ID, "DPS_BOOK_BANK_ID")
   Call cls.SetValue(COL.DPS_BOOK_BANK_NO, "DPS_BOOK_BANK_NO")
   Call cls.SetValue(COL.DPS_BOOK_BANK_NAME, "DPS_BOOK_BANK_NAME")
   Call cls.SetValue(COL.DPS_SEQ_NO, "DPS_SEQ_NO")
   Call cls.SetValue(COL.Remark, "REMARK")

   mCArray.Clear
   
   ReDim pData(COL.count) As String
   For i = 0 To Rowcount - 1
      pData(COL.RCP_ID) = cls.GetValue(COL.RCP_ID)
      pData(COL.RCP_NO) = cls.GetValue(COL.RCP_NO)
      pData(COL.RCP_DATE) = ThaiDate(cls.GetValue(COL.RCP_DATE))
      pData(COL.REVENUE_TYPE_ID) = cls.GetValue(COL.REVENUE_TYPE_ID)
      pData(COL.REVENUE_TYPE_NAME) = cls.GetValue(COL.REVENUE_TYPE_NAME)
      pData(COL.RCP_AMT) = Format_Number(cls.GetValue(COL.RCP_AMT))
      pData(COL.PAY_TYPE) = cls.GetValue(COL.PAY_TYPE)
      pData(COL.RV_CHEQUE_ID) = cls.GetValue(COL.RV_CHEQUE_ID)
      pData(COL.RV_CHEQUE_NO) = cls.GetValue(COL.RV_CHEQUE_NO)
      pData(COL.RV_CHEQUE_BRANCH) = cls.GetValue(COL.RV_CHEQUE_BRANCH)
      pData(COL.RV_CHEQUE_DATE) = ThaiDate(cls.GetValue(COL.RV_CHEQUE_DATE))
      pData(COL.RV_BANK_NAME) = cls.GetValue(COL.RV_BANK_NAME)
      pData(COL.PAYEE_NAME) = cls.GetValue(COL.PAYEE_NAME)
      If pData(COL.PAY_TYPE) = "CS" Then
         pData(COL.PAY_TYPE_DESC) = "เงินสด"
      ElseIf pData(COL.PAY_TYPE) = "CQ" Then
         pData(COL.PAY_TYPE_DESC) = "เช็ค"
      ElseIf pData(COL.PAY_TYPE) = "BO" Then
         pData(COL.PAY_TYPE_DESC) = "โอนเงิน"
      End If

      pData(COL.DPS_BOOK_BANK_ID) = cls.GetValue(COL.DPS_BOOK_BANK_ID)
      pData(COL.DPS_BOOK_BANK_NO) = cls.GetValue(COL.DPS_BOOK_BANK_NO)
      pData(COL.DPS_BOOK_BANK_NAME) = cls.GetValue(COL.DPS_BOOK_BANK_NAME)
      pData(COL.DPS_SEQ_NO) = cls.GetValue(COL.DPS_SEQ_NO)
      pData(COL.Remark) = cls.GetValue(COL.Remark)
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

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   Dim enErrType As Enum_ErrorType

   ValidateData = False
   Set mClsOrg = New clsOrg
   If Trim$(mskOrg.Text) = gConstOrgFormat Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblOrg.Caption, "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If mskOrg.Visible And mskOrg.Enabled Then mskOrg.SetFocus
      GoTo BEFORE_EXIT
   End If
'   If Not Trim$(mskOrg.Text) = gConstOrgFormat Then
'      If GetOrg_Acc(mClsOrg, mskOrg) Then
'         txtOrgName.Text = mClsOrg.ORG_NAME
'         mskOrg.Text = mClsOrg.ORG_FULLCODE
'      Else
'         GoTo BEFORE_EXIT
'      End If
'
'   End If
   
   If Not AccValidate_Date_FromTo_Ex(mskDate(INDEX_FROM), mskDate(INDEX_TO), lblDate.Caption & "(จาก)", lblDate.Caption & "(ถึง)", False, False, False, enErrType) Then
      mLock.UnlockUI
      Select Case enErrType
         Case ERR_TYPE_FROM
            If mskDate(INDEX_FROM).Enabled Then
               mskDate(INDEX_FROM).SetFocus
            End If
         Case ERR_TYPE_TO
            If mskDate(INDEX_TO).Enabled Then
               mskDate(INDEX_TO).SetFocus
            End If
      End Select
      GoTo BEFORE_EXIT
   End If

   If Not AccValidate_TextBox_FromTo(txtReceiptNo(INDEX_FROM), txtReceiptNo(INDEX_TO), lblReceiptNo.Caption & "(จาก)", lblReceiptNo.Caption & "(ถึง)", False, False, TextBoxStyle_String, enErrType) Then
      mLock.UnlockUI
      Select Case enErrType
         Case ERR_TYPE_FROM
            If txtReceiptNo(INDEX_FROM).Enabled Then
               txtReceiptNo(INDEX_FROM).SetFocus
            End If
         Case ERR_TYPE_TO
            If txtReceiptNo(INDEX_TO).Enabled Then
               txtReceiptNo(INDEX_TO).SetFocus
            End If
      End Select
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub grdData_DblClick()
On Error GoTo ErrHandle

   DoSelect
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

Private Sub mskDate_Change(Index As Integer)
   ClearGrid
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

Private Sub txtReceiptNo_Click(Index As Integer)
   ClearGrid
End Sub
