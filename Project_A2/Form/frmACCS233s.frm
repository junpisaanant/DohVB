VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS233s 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "แก้ไข / ยกเลิกการยึดเงินประกันสัญญา [ACCS269]"
   ClientHeight    =   6495
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   9900
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6495
   ScaleWidth      =   9900
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   120
      TabIndex        =   1
      Top             =   6030
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   8490
      TabIndex        =   2
      Top             =   6030
      Width           =   1335
   End
   Begin GridEX20.GridEX grdData 
      Height          =   5850
      Left            =   120
      TabIndex        =   0
      Top             =   60
      Width           =   9705
      _ExtentX        =   17119
      _ExtentY        =   10319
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
      FormatStyle(1)  =   "frmACCS233s.frx":0000
      FormatStyle(2)  =   "frmACCS233s.frx":015C
      FormatStyle(3)  =   "frmACCS233s.frx":020C
      FormatStyle(4)  =   "frmACCS233s.frx":02C0
      FormatStyle(5)  =   "frmACCS233s.frx":0398
      FormatStyle(6)  =   "frmACCS233s.frx":0450
      FormatStyle(7)  =   "frmACCS233s.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmACCS233s.frx":0550
   End
End
Attribute VB_Name = "frmACCS233s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmACCS233s"
Private Const SCREEN_ID = "ACCS233s"
Private Const TITLE_NAME = "ข้อมูลการรับเงินประกันสัญญา / เงินหลักประกันสู้ราคาขายทอดตลาด"

Private Enum COL
   doc_date
   doc_no
   BAIL_TYPE_DESC
   REF_DOC_NO
   RCP_CRT_AMT
   RE_CRT_AMT
   BALANCE_AMT
   CRT_BAIL_ID
   BAIL_TYPE
   SEND_FLAG
   RCP_BUDGET_YEAR
   DOH_NO
   count
End Enum

Private mLock As ClsLockUI
Private iMode As Enum_ScrMode
Private mGridEX As CGridEX
Private mArray As CgrdArray
Private mCancel As Boolean
Private mLoadComplete As Boolean
Private mCrtlId As String
Private mOrgID As String
Private mBudgetYear As String
Private mRefDocNo As String
Private mBalanceAmt As String
Private mRcpCrtAmt As String
Private mDocNo As String
Private mDocDate As String
Private mCrtBailId As String
Private mSendFlag As String
Private mBailTypeDesc As String
Private mSrhFlag As String
Private mRcpBudgetYear As String

Public Property Get pSendFlag() As String
   pSendFlag = mSendFlag
End Property

Public Property Get pRefDocNo() As String
   pRefDocNo = mRefDocNo
End Property

Public Property Get pRcpCrtAmt() As String
   pRcpCrtAmt = mRcpCrtAmt
End Property

Public Property Get pBalanceAmt() As String
   pBalanceAmt = mBalanceAmt
End Property

Public Property Get pDocNo() As String
   pDocNo = mDocNo
End Property

Public Property Get pDocDate() As String
    pDocDate = mDocDate
End Property

Public Property Get pBailTypeDesc() As String
   pBailTypeDesc = mBailTypeDesc
End Property

Public Property Get pCrtBailId() As String
   pCrtBailId = mCrtBailId
End Property

Public Property Get pRcpBudgetYear() As String
   pRcpBudgetYear = mRcpBudgetYear
End Property

Public Property Get pCancel() As Boolean
   pCancel = mCancel
End Property

Public Property Let pBudgetYear(val As String)
   mBudgetYear = val
End Property

Public Property Let pOrgId(val As String)
   mOrgID = val
End Property

Public Property Let pCrtId(val As String)
   mCrtlId = val
End Property

Public Property Let pSrhFlag(val As String)
   mSrhFlag = val
End Property

Private Sub SelectData()
On Error GoTo ErrHandle
   Dim row As Long
   
   row = grdData.row
   
   If row < 1 Or mArray.ItemCount <= 0 Then GoTo BEFORE_EXIT
   
   mRefDocNo = mArray(row, COL.REF_DOC_NO)
   mBalanceAmt = mArray(row, COL.BALANCE_AMT)
   mRcpCrtAmt = mArray(row, COL.RCP_CRT_AMT)
   mDocNo = mArray(row, COL.doc_no)
   mDocDate = mArray(row, COL.doc_date)
   mBailTypeDesc = mArray(row, COL.BAIL_TYPE_DESC)
   mCrtBailId = mArray(row, COL.CRT_BAIL_ID)
   mSendFlag = mArray(row, COL.SEND_FLAG)
   mRcpBudgetYear = mArray(row, COL.RCP_BUDGET_YEAR)
   mCancel = False
   
   Me.Hide
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectData")
   err.Raise gErrhandler.LastErrNo, "SelectData", gErrhandler.LastErrMsg
End Sub
Private Sub cmdSelect_Click()
On Error GoTo ErrHandle
   
   Call SelectData
   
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
   Dim i As Integer
   Set mLock = New ClsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   mCancel = True
   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"
   Call InitForm_Style(Me, True, True)
   Call initGrid
   mLoadComplete = A2_LstCreditorBailReceipt
   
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

'=================================== Button ===================================

Private Sub cmdOK_Click()
On Error GoTo ErrHandle
    
    Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdOK_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
    
    Me.Hide

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function A2_LstCreditorBailReceipt() As Boolean
On Error GoTo ErrHandle
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim cls As clsPipeData
   Dim i As Long
   Dim rowCount As Long
   Dim sDohNo As String
   Dim bailDesc As String
   Dim pData() As String
   
   cmdSelect.Enabled = False
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mOrgID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CREDITOR_ID", mCrtlId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "OUTPUT_OPTION", "L") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SHR_FLAG", mSrhFlag) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "A2_LstCreditorBailReceipt", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   mArray.Clear
   rowCount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))
   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, ColumnPipe, rowCount, COL.count, rcode) Then GoTo BEFORE_EXIT
   Call cls.SetValue(COL.BAIL_TYPE, "BAIL_TYPE")
   Call cls.SetValue(COL.BAIL_TYPE_DESC, "BAIL_TYPE_DESC")
   Call cls.SetValue(COL.BALANCE_AMT, "BALANCE_AMT")
   Call cls.SetValue(COL.RCP_CRT_AMT, "RCP_CRT_AMT")
   Call cls.SetValue(COL.CRT_BAIL_ID, "CRT_BAIL_ID")
   Call cls.SetValue(COL.doc_date, "DOC_DATE")
   Call cls.SetValue(COL.doc_no, "DOC_NO")
   Call cls.SetValue(COL.RE_CRT_AMT, "RE_CRT_AMT")
   Call cls.SetValue(COL.REF_DOC_NO, "REF_DOC_NO")
   Call cls.SetValue(COL.SEND_FLAG, "SEND_STATUS")
   Call cls.SetValue(COL.RCP_BUDGET_YEAR, "RCP_BUDGET_YEAR")
   Call cls.SetValue(COL.DOH_NO, "DOH_NO")
   
   For i = 1 To rowCount
      ReDim pData(0 To COL.count) As String
      pData(COL.BAIL_TYPE) = cls.GetValue(COL.BAIL_TYPE)
      bailDesc = cls.GetValue(COL.BAIL_TYPE_DESC)
      sDohNo = cls.GetValue(COL.DOH_NO)
      pData(COL.BAIL_TYPE_DESC) = bailDesc & IIf(sDohNo <> "", " ของเครื่องจักรกลหมายเลข " & Format_Machine(sDohNo), "")
      pData(COL.BALANCE_AMT) = Format_Money(cls.GetValue(COL.BALANCE_AMT))
      pData(COL.RCP_CRT_AMT) = Format_Money(cls.GetValue(COL.RCP_CRT_AMT))
      pData(COL.CRT_BAIL_ID) = cls.GetValue(COL.CRT_BAIL_ID)
      pData(COL.doc_date) = ThaiDate(cls.GetValue(COL.doc_date))
      pData(COL.doc_no) = cls.GetValue(COL.doc_no)
      pData(COL.RE_CRT_AMT) = Format_Money(cls.GetValue(COL.RE_CRT_AMT))
      pData(COL.REF_DOC_NO) = cls.GetValue(COL.REF_DOC_NO)
      pData(COL.SEND_FLAG) = cls.GetValue(COL.SEND_FLAG)
      pData(COL.RCP_BUDGET_YEAR) = cls.GetValue(COL.RCP_BUDGET_YEAR)
      mArray.Add pData
      
   Next i
   cmdSelect.Enabled = True
   
BEFORE_EXIT:
   mGridEX.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_LstCreditorBailReceipt")
   err.Raise gErrhandler.LastErrNo, "A2_LstCreditorBailReceipt", gErrhandler.LastErrMsg
End Function

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

   Set mGridEX = New CGridEX
   Set mArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)


   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่รับเงิน", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบเสร็จรับเงิน", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายละเอียด", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เอกสารอ้างอิง", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินประกัน", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ยึด/คืน", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินคงเหลือ", 4, jgexAlignRight)




   m_TotalWidth = 24

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 480)

   Call mArray.Init(COL.count)
   Call mGridEX.InitObject(grdData, mArray, , False)


   grdData.Columns(1).Width = 1140
   grdData.Columns(2).Width = 1650
   grdData.Columns(3).Width = 3200
   grdData.Columns(4).Width = 1425
   grdData.Columns(5).Width = 1395
   grdData.Columns(6).Width = 1515
   grdData.Columns(7).Width = 1440


   mGridEX.AutoSortColumn = False
   mGridEX.NotColumnResize = True
   grdData.AllowEdit = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitgrdData", gErrhandler.LastErrMsg
End Sub


Private Sub grdData_DblClick()
On Error GoTo ErrHandle
   Call SelectData
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
