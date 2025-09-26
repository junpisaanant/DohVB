VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS233c 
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
      FormatStyle(1)  =   "frmACCS233c.frx":0000
      FormatStyle(2)  =   "frmACCS233c.frx":015C
      FormatStyle(3)  =   "frmACCS233c.frx":020C
      FormatStyle(4)  =   "frmACCS233c.frx":02C0
      FormatStyle(5)  =   "frmACCS233c.frx":0398
      FormatStyle(6)  =   "frmACCS233c.frx":0450
      FormatStyle(7)  =   "frmACCS233c.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmACCS233c.frx":0550
   End
End
Attribute VB_Name = "frmACCS233c"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmACCS233c"
Private Const SCREEN_ID = "ACCS233c"
Private Const TITLE_NAME = "ข้อมูลเช็คที่รอการจ่าย"



Private Enum COL
   CHEQUE_NO
   CHEQUE_DATE
   PAYEE
   CHEQUE_AMT
   BOOK_BANK_NAME
   CHEQUE_ID
   count
End Enum

Private mLock As ClsLockUI
Private iMode As Enum_ScrMode
Private mGridEX As CGridEX
Private mArray As CgrdArray
Private mCancel As Boolean
Private mOrgID As String

Private mChequeNo As String
Private mChequeAmt As String
Private mChequeId As String
Private mChequeDate As String
Private mPayee As String
Private mBookBankName As String

Private mBailTypeDesc As String


Public Property Get pCancel() As Boolean
   pCancel = mCancel
End Property
Public Property Get pChequeAmt() As String
   pChequeAmt = mChequeAmt
End Property
Public Property Get pChequeNo() As String
   pChequeNo = mChequeNo
End Property
Public Property Get pChequeId() As String
   pChequeId = mChequeId
End Property
Public Property Get pChequeDate() As String
   pChequeDate = mChequeDate
End Property
Public Property Get pPayee() As String
   pPayee = mPayee
End Property

Public Property Get pBookbankName() As String
   pBookbankName = mBookBankName
End Property

Public Property Let pOrgId(val As String)
   mOrgID = val
End Property



Private Sub SelectData()
On Error GoTo ErrHandle
   Dim Row As Long
   
   Row = grdData.Row
   
   If Row < 1 Or mArray.ItemCount <= 0 Then GoTo BEFORE_EXIT
   mChequeDate = mArray(Row, COL.CHEQUE_DATE)
   mChequeId = mArray(Row, COL.CHEQUE_ID)
   mChequeNo = mArray(Row, COL.CHEQUE_NO)
   mPayee = mArray(Row, COL.PAYEE)
   mBookBankName = mArray(Row, COL.BOOK_BANK_NAME)
   mChequeAmt = mArray(Row, COL.CHEQUE_AMT)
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
   cmdSelect.Enabled = A2_LstChequeForRefund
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
Private Function A2_LstChequeForRefund() As Boolean
On Error GoTo ErrHandle
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim cls As clsPipeData
   Dim i As Long
   Dim RowCount As Long
   Dim pData() As String
   
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mOrgID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "OUTPUT_OPTION", "L") Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "A2_LstChequeForRefund", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   mArray.Clear
   RowCount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))
   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, ColumnPipe, RowCount, COL.count, rcode) Then GoTo BEFORE_EXIT
   Call cls.SetValue(COL.CHEQUE_ID, "CHEQUE_ID")
   Call cls.SetValue(COL.CHEQUE_NO, "CHEQUE_NO")
   Call cls.SetValue(COL.CHEQUE_DATE, "CHEQUE_DATE")
   Call cls.SetValue(COL.PAYEE, "PAYEE")
   Call cls.SetValue(COL.CHEQUE_AMT, "CHEQUE_AMT")
   Call cls.SetValue(COL.BOOK_BANK_NAME, "BOOK_BANK_NAME")

   
   For i = 1 To RowCount
      ReDim pData(0 To COL.count) As String
      pData(COL.CHEQUE_ID) = cls.GetValue(COL.CHEQUE_ID)
      pData(COL.CHEQUE_NO) = cls.GetValue(COL.CHEQUE_NO)
      pData(COL.CHEQUE_DATE) = ThaiDate(cls.GetValue(COL.CHEQUE_DATE))
      pData(COL.PAYEE) = cls.GetValue(COL.PAYEE)
      pData(COL.CHEQUE_AMT) = Format_Money(cls.GetValue(COL.CHEQUE_AMT))
      pData(COL.BOOK_BANK_NAME) = cls.GetValue(COL.BOOK_BANK_NAME)
      mArray.Add pData
   Next i
   A2_LstChequeForRefund = True
BEFORE_EXIT:
   mGridEX.Rebind
   Set cls = Nothing
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Set cls = Nothing
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_LstChequeForRefund")
   err.Raise gErrhandler.LastErrNo, "A2_LstChequeForRefund", gErrhandler.LastErrMsg
End Function

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

   Set mGridEX = New CGridEX
   Set mArray = New CgrdArray

   Call Grid_Init_Default(grdData, True, True, True)


   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เช็ค", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เช็ค", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จ่ายให้", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จ่ายจากบัญชี", 5, jgexAlignLeft)

   m_TotalWidth = 20

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 480)

   Call mArray.Init(COL.count)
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
