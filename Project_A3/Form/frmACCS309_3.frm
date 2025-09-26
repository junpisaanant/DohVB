VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS309_3 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ข้อมูลใบเสร็จ / สัญญาการยืมเงินทดรองจ่าย [ACCS309_3]"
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
         _extentx        =   7091
         _extenty        =   556
         backcolor       =   14737632
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         enabled         =   0
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   "สำนักเครื่องกลและสื่อสาร"
         id              =   ""
         fixlength       =   0
         textfont        =   "frmACCS309_3.frx":0000
         textfont        =   "frmACCS309_3.frx":002C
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
         _extentx        =   2778
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         maxlength       =   20
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmACCS309_3.frx":0058
         textfont        =   "frmACCS309_3.frx":0084
      End
      Begin EMS.SmartTextBox txtReceiptNo 
         Height          =   315
         Index           =   1
         Left            =   3825
         TabIndex        =   9
         Top             =   1500
         Width           =   1575
         _extentx        =   2778
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         maxlength       =   20
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmACCS309_3.frx":00B0
         textfont        =   "frmACCS309_3.frx":00DC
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
         Caption         =   "วันที่เอกสาร"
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
         Caption         =   "ประเภทเอกสาร"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   420
         TabIndex        =   17
         Top             =   720
         Width           =   1245
      End
      Begin VB.Label lblReceiptNo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่เอกสาร"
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
      FormatStyle(1)  =   "frmACCS309_3.frx":0108
      FormatStyle(2)  =   "frmACCS309_3.frx":0264
      FormatStyle(3)  =   "frmACCS309_3.frx":0314
      FormatStyle(4)  =   "frmACCS309_3.frx":03C8
      FormatStyle(5)  =   "frmACCS309_3.frx":04A0
      FormatStyle(6)  =   "frmACCS309_3.frx":0558
      FormatStyle(7)  =   "frmACCS309_3.frx":0638
      ImageCount      =   0
      PrinterProperties=   "frmACCS309_3.frx":0658
   End
End
Attribute VB_Name = "frmACCS309_3"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS309_3"
Private Const SCREEN_ID = "ACCS309_3"
Private Const TITLE_NAME = "ข้อมูลใบเสร็จ / สัญญาการยืมเงินทดรองจ่าย"

Private Const BANK_TRANSF_REF_NO_TYPE_RECEIPT As String = "R"
Private Const BANK_TRANSF_REF_NO_TYPE_BORROW As String = "B"

Private Const BAIL_TYPE_CODE_A20 = "A20"
Private Const BAIL_TYPE_CODE_A21 = "A21"
Private Const BAIL_TYPE_CODE_A22 = "A22"
Private Const BAIL_TYPE_CODE_A23 = "A23"
Private Const BAIL_TYPE_CODE_A38 = "A38"
Private Const BAIL_TYPE_CODE_A39 = "A39"
Private Const BAIL_TYPE_CODE_A43 = "A43"
Private Const BAIL_TYPE_CODE_A32 = "A32"
Private Const BAIL_TYPE_CODE_A40 = "A40"
Private Const BAIL_TYPE_CODE_A31 = "A31"

Private Const BAIL_TYPE_NAME_A20 As String = "ใบเสร็จรับเงิน ค่าเช่าเครื่องจักรกล (งานบำรุง)"
Private Const BAIL_TYPE_NAME_A21 As String = "ใบเสร็จรับเงิน ค่าเช่าเครื่องจักรกล (งานก่อสร้าง)"
Private Const BAIL_TYPE_NAME_A22 As String = "ใบเสร็จรับเงิน ค่าขายทอดตลาด เครื่องจักรกล"
Private Const BAIL_TYPE_NAME_A23 As String = "ใบเสร็จรับเงิน ค่าขายทอดตลาด พัสดุชำรุด"
Private Const BAIL_TYPE_NAME_A38 As String = "ใบเสร็จรับเงิน ค่าขายทอดตลาด ครุภัณฑ์สำนักงาน"
Private Const BAIL_TYPE_NAME_A39 As String = "ใบเสร็จรับเงิน ค่าขายทอดตลาด อาคาร / สำนักงาน"
Private Const BAIL_TYPE_NAME_A43 As String = "ใบเสร็จรับเงิน ค่าขายทอดตลาด ครุภัณฑ์สำรวจ"
Private Const BAIL_TYPE_NAME_A32 As String = "ใบเสร็จรับเงิน ส่งคืนเงินค่าจ้างชั่วคราว / ค่าครองชีพพิเศษ"
Private Const BAIL_TYPE_NAME_A40 As String = "ใบเสร็จรับเงิน ส่งคืนเงินประเภทอื่น ๆ เช่น เงินประกันสังคม"
Private Const BAIL_TYPE_NAME_A31 As String = "สัญญาการยืมเงินทดรองจ่าย"

Private Const INDEX_FROM As Integer = 0
Private Const INDEX_TO As Integer = 1

Private Enum COL
   DOC_ID = 0
   DOC_DATE
   doc_no
   REF_DOC_TYPE_NAME
   TRANS_TYPE_DESC
   BANK_TRANSF_AMT
   TRANS_TYPE
   DPS_BOOK_BANK_ID
   DPS_BOOK_BANK_NO
   DPS_BOOK_BANK_NAME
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
Private mSelected As Boolean

Private mDocRefId As String
Private mDocRefNo As String
Private mDocRefDate As String
Private mBankTransfAmt As Double
Private mTransfType As String
Private mDpsBookBankId As String
Private mDpsBookBankNo As String
Private mDpsBookBankName As String
Private mRemark As String

Private mRevenueTypeId As String
Private mBankTransfType As String
Private mRefDocType As String

Public Property Get P_CANCEL() As Boolean
   P_CANCEL = m_Cancel
End Property

Public Property Get P_SELECTED() As String
   P_SELECTED = mSelected
End Property

Public Property Get P_DOC_REF_ID() As String
   P_DOC_REF_ID = mDocRefId
End Property

Public Property Get P_DOC_REF_DATE() As String
   P_DOC_REF_DATE = mDocRefDate
End Property

Public Property Get P_DOC_REF_NO() As String
   P_DOC_REF_NO = mDocRefNo
End Property

Public Property Get P_BANK_TRANSF_AMT() As Double
   P_BANK_TRANSF_AMT = mBankTransfAmt
End Property

Public Property Get P_TRANS_TYPE() As String
   P_TRANS_TYPE = mTransfType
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

Public Property Get P_REMARK() As String
   P_REMARK = mRemark
End Property

Public Property Let pRevenueTypeId(sVal As String)
   mRevenueTypeId = sVal
End Property

Public Property Let pBankTransfType(sVal As String)
   mBankTransfType = sVal
End Property

Public Property Let pRefDocType(sVal As String)
   mRefDocType = sVal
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

      mDocRefId = mCArray(grdData.Row, COL.DOC_ID)
      mDocRefNo = mCArray(grdData.Row, COL.doc_no)
      mDocRefDate = mCArray(grdData.Row, COL.DOC_DATE)
      mTransfType = mCArray(grdData.Row, COL.TRANS_TYPE)
      mBankTransfAmt = val(Unformat_Money(mCArray(grdData.Row, COL.BANK_TRANSF_AMT)))
      mDpsBookBankId = mCArray(grdData.Row, COL.DPS_BOOK_BANK_ID)
      mDpsBookBankNo = mCArray(grdData.Row, COL.DPS_BOOK_BANK_NO)
      mDpsBookBankName = mCArray(grdData.Row, COL.DPS_BOOK_BANK_NAME)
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
   If Not mLock.LockUI Then Exit Sub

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
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "DOC_REF_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เอกสาร", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เอกสาร", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทรายการ", 8, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชำระด้วย", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 5, jgexAlignRight)

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 250)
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

Private Function initComboBailType() As Boolean
On Error GoTo ErrHandle
   initComboBailType = True

   If mRefDocType = BANK_TRANSF_REF_NO_TYPE_RECEIPT Then
      Call cboBailType.AddItem(BAIL_TYPE_NAME_A20)
      Call cboBailType.AddItem(BAIL_TYPE_NAME_A21)
      Call cboBailType.AddItem(BAIL_TYPE_NAME_A22)
      Call cboBailType.AddItem(BAIL_TYPE_NAME_A23)
      Call cboBailType.AddItem(BAIL_TYPE_NAME_A38)
      Call cboBailType.AddItem(BAIL_TYPE_NAME_A39)
      Call cboBailType.AddItem(BAIL_TYPE_NAME_A43)
      Call cboBailType.AddItem(BAIL_TYPE_NAME_A32)
      Call cboBailType.AddItem(BAIL_TYPE_NAME_A40)
   End If

   If mRefDocType = BANK_TRANSF_REF_NO_TYPE_BORROW Then
      Call cboBailType.AddItem(BAIL_TYPE_NAME_A31)
   End If

   Call cboBailType.AddItem(ALL_NAME)
   cboBailType.listindex = -1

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
   If cboBailType.Text = BAIL_TYPE_NAME_A20 Then
      s = BAIL_TYPE_CODE_A20
   ElseIf cboBailType.Text = BAIL_TYPE_NAME_A21 Then
      s = BAIL_TYPE_CODE_A21
   ElseIf cboBailType.Text = BAIL_TYPE_NAME_A22 Then
      s = BAIL_TYPE_CODE_A22
   ElseIf cboBailType.Text = BAIL_TYPE_NAME_A23 Then
      s = BAIL_TYPE_CODE_A23
   ElseIf cboBailType.Text = BAIL_TYPE_NAME_A31 Then
      s = BAIL_TYPE_CODE_A31
   ElseIf cboBailType.Text = BAIL_TYPE_NAME_A38 Then
      s = BAIL_TYPE_CODE_A38
   ElseIf cboBailType.Text = BAIL_TYPE_NAME_A39 Then
      s = BAIL_TYPE_CODE_A39
   ElseIf cboBailType.Text = BAIL_TYPE_NAME_A43 Then
      s = BAIL_TYPE_CODE_A43
   ElseIf cboBailType.Text = BAIL_TYPE_NAME_A32 Then
      s = BAIL_TYPE_CODE_A32
   ElseIf cboBailType.Text = BAIL_TYPE_NAME_A40 Then
      s = BAIL_TYPE_CODE_A40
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
   If Not SASDAddVar(gSaSc, pSASD, "REF_DOC_TYPE", mRefDocType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BAIL_TYPE", bailType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REVENUE_TYPE_ID", mRevenueTypeId) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE_FR", DateDMY2YMD(mskDate(INDEX_FROM).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE_TO", DateDMY2YMD(mskDate(INDEX_TO).Text)) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO_FR", Trim$(txtReceiptNo(INDEX_FROM).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO_TO", Trim$(txtReceiptNo(INDEX_TO).Text)) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "A3_LstTransfForBankTrans", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   Rowcount = val(SASDGetValue(gSaSc, rcode, row_count))

   Set cls = New clsPipeData
   Call cls.Init(gSaSc, columnpipe, Rowcount, COL.count, rcode)
   Call cls.SetValue(COL.DOC_ID, "DOC_ID")
   Call cls.SetValue(COL.doc_no, "DOC_NO")
   Call cls.SetValue(COL.DOC_DATE, "DOC_DATE")
   Call cls.SetValue(COL.REF_DOC_TYPE_NAME, "REF_DOC_TYPE_NAME")
   Call cls.SetValue(COL.TRANS_TYPE, "TRANS_TYPE")
   Call cls.SetValue(COL.BANK_TRANSF_AMT, "BANK_TRANSF_AMT")
   Call cls.SetValue(COL.DPS_BOOK_BANK_ID, "DPS_BOOK_BANK_ID")
   Call cls.SetValue(COL.DPS_BOOK_BANK_NO, "DPS_BOOK_BANK_NO")
   Call cls.SetValue(COL.DPS_BOOK_BANK_NAME, "DPS_BOOK_BANK_NAME")
   Call cls.SetValue(COL.Remark, "REMARK")

   mCArray.Clear
   ReDim pData(COL.count) As String
   For i = 0 To Rowcount - 1
      pData(COL.DOC_ID) = cls.GetValue(COL.DOC_ID)
      pData(COL.doc_no) = cls.GetValue(COL.doc_no)
      pData(COL.DOC_DATE) = ThaiDate(cls.GetValue(COL.DOC_DATE))
      pData(COL.REF_DOC_TYPE_NAME) = cls.GetValue(COL.REF_DOC_TYPE_NAME)
      pData(COL.TRANS_TYPE) = cls.GetValue(COL.TRANS_TYPE)
      If pData(COL.TRANS_TYPE) = "T" Then
         pData(COL.TRANS_TYPE_DESC) = "โอนเงิน"
      End If
      pData(COL.BANK_TRANSF_AMT) = Format_Number(cls.GetValue(COL.BANK_TRANSF_AMT))
      pData(COL.DPS_BOOK_BANK_ID) = cls.GetValue(COL.DPS_BOOK_BANK_ID)
      pData(COL.DPS_BOOK_BANK_NO) = cls.GetValue(COL.DPS_BOOK_BANK_NO)
      pData(COL.DPS_BOOK_BANK_NAME) = cls.GetValue(COL.DPS_BOOK_BANK_NAME)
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
