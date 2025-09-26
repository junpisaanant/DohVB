VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS235s 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ข้อมูลการรับเงินประกันตัวลูกจ้าง"
   ClientHeight    =   6495
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   9900
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6495
   ScaleWidth      =   9900
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   90
      TabIndex        =   1
      Top             =   6030
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   8460
      TabIndex        =   2
      Top             =   6030
      Width           =   1335
   End
   Begin GridEX20.GridEX grdData 
      Height          =   5850
      Left            =   90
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
      FormatStyle(1)  =   "frmACCS235s.frx":0000
      FormatStyle(2)  =   "frmACCS235s.frx":015C
      FormatStyle(3)  =   "frmACCS235s.frx":020C
      FormatStyle(4)  =   "frmACCS235s.frx":02C0
      FormatStyle(5)  =   "frmACCS235s.frx":0398
      FormatStyle(6)  =   "frmACCS235s.frx":0450
      FormatStyle(7)  =   "frmACCS235s.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmACCS235s.frx":0550
   End
End
Attribute VB_Name = "frmACCS235s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmACCS235s"
Private Const SCREEN_ID = "ACCS235s"
Private Const TITLE_NAME = "ข้อมูลการรับเงินประกันตัวลูกจ้าง"

Private Enum COL
   C_DOC_DATE
   C_DOC_NO
   C_EMP_AMT
   C_RE_EMP_AMT
   C_BALANCE_AMT
   C_EMP_BAIL_ID
   C_SEND_FLAG
   C_EMP_BUDGET_YEAR
   C_COUNT
End Enum

Private mLock As ClsLockUI
Private iMode As Enum_ScrMode
Private mGridEX As CGridEX
Private mArray As CgrdArray
Private mCancel As Boolean
Private mLoadComplete As Boolean
Private mEmpBBID As String
Private mOrgID As String
Private mBudgetYear As String
Private mRefDocNo As String
Private mBalanceAmt As String
Private mDocDate As String
Private mEmpId As String
Private mEmpAmt As String
Private mSendFlag As String
Private mEmpBailFlag As String
Private mEmpBudgetYear As String

Public Property Get pRefDocNo() As String
   pRefDocNo = mRefDocNo
End Property

Public Property Get pBalanceAmt() As String
   pBalanceAmt = mBalanceAmt
End Property

Public Property Get pDocDate() As String
    pDocDate = mDocDate
End Property

Public Property Get pEmpId() As String
   pEmpId = mEmpId
End Property

Public Property Get pEmpAmt() As String
   pEmpAmt = mEmpAmt
End Property

Public Property Get pSendFlag() As String
   pSendFlag = mSendFlag
End Property

Public Property Get pEmpBugetYear() As String
   pEmpBugetYear = mEmpBudgetYear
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

Public Property Let pEmpBbId(val As String)
   mEmpBBID = val
End Property

Public Property Let pEmpBailFlag(val As String)
   mEmpBailFlag = val
End Property


Private Sub SelectData()
On Error GoTo ErrHandle
   Dim Row As Long
   
   Row = grdData.Row
   
   If Row < 1 Or mArray.ItemCount <= 0 Then GoTo BEFORE_EXIT
   
   mRefDocNo = mArray(Row, COL.C_DOC_NO)
   mBalanceAmt = mArray(Row, COL.C_BALANCE_AMT)
   mDocDate = mArray(Row, COL.C_DOC_DATE)
   mEmpId = mArray(Row, COL.C_EMP_BAIL_ID)
   mEmpAmt = mArray(Row, COL.C_EMP_AMT)
   mSendFlag = mArray(Row, COL.C_SEND_FLAG)
   mEmpBudgetYear = mArray(Row, COL.C_EMP_BUDGET_YEAR)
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
   Call InitForm_Style(Me, True, True)
   Call initGrid
   mLoadComplete = A2_LstEmployeeBailReceipt
   
   If grdData.rowcount > 0 Then
      cmdSelect.Enabled = True
   Else
      cmdSelect.Enabled = False
   End If
   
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
Private Function A2_LstEmployeeBailReceipt() As Boolean
On Error GoTo ErrHandle
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim cls As clsPipeData
   Dim i As Long
   Dim rowcount As Long
   Dim pData() As String
   
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mOrgID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EMP_BB_ID", mEmpBBID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "OUTPUT_OPTION", "L") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EMP_BAIL_FLAG", mEmpBailFlag) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "A2_LstEmployeeBailReceipt", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   mArray.Clear
   rowcount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))
   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, columnpipe, rowcount, COL.C_COUNT, rcode) Then GoTo BEFORE_EXIT
   Call cls.SetValue(COL.C_DOC_DATE, "DOC_DATE")
   Call cls.SetValue(COL.C_DOC_NO, "DOC_NO")
   Call cls.SetValue(COL.C_EMP_AMT, "EMP_AMT")
   Call cls.SetValue(COL.C_RE_EMP_AMT, "RE_EMP_AMT")
   Call cls.SetValue(COL.C_BALANCE_AMT, "BALANCE_AMT")
   Call cls.SetValue(COL.C_EMP_BAIL_ID, "EMP_BAIL_ID")
   Call cls.SetValue(COL.C_SEND_FLAG, "SEND_STATUS")
   Call cls.SetValue(COL.C_EMP_BUDGET_YEAR, "EMP_BUDGET_YEAR")
   
   For i = 1 To rowcount
      ReDim pData(0 To COL.C_COUNT) As String
      pData(COL.C_DOC_DATE) = ThaiDate(cls.GetValue(COL.C_DOC_DATE))
      pData(COL.C_DOC_NO) = cls.GetValue(COL.C_DOC_NO)
      pData(COL.C_EMP_AMT) = Format_Money(cls.GetValue(COL.C_EMP_AMT))
      pData(COL.C_RE_EMP_AMT) = Format_Money(cls.GetValue(COL.C_RE_EMP_AMT))
      pData(COL.C_BALANCE_AMT) = Format_Money(cls.GetValue(COL.C_BALANCE_AMT))
      pData(COL.C_EMP_BAIL_ID) = cls.GetValue(COL.C_EMP_BAIL_ID)
      pData(COL.C_SEND_FLAG) = cls.GetValue(COL.C_SEND_FLAG)
      pData(COL.C_EMP_BUDGET_YEAR) = cls.GetValue(COL.C_EMP_BUDGET_YEAR)
      
      mArray.Add pData
      
   Next i
   
BEFORE_EXIT:
   mGridEX.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_LstEmployeeBailReceipt")
   err.Raise gErrhandler.LastErrNo, "A2_LstEmployeeBailReceipt", gErrhandler.LastErrMsg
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
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบเสร็จรับเงิน", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินประกัน", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ยึด/คืน", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินประกันคงเหลือ", 4, jgexAlignRight)

   m_TotalWidth = 19

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)

   Call mArray.Init(COL.C_COUNT)
   Call mGridEX.InitObject(grdData, mArray, , False)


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
