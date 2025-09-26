VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS254 
   BackColor       =   &H80000014&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Form1"
   ClientHeight    =   2400
   ClientLeft      =   105
   ClientTop       =   675
   ClientWidth     =   10350
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2400
   ScaleWidth      =   10350
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdSelece 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   90
      TabIndex        =   2
      Top             =   1950
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ออก"
      Height          =   375
      Left            =   8940
      TabIndex        =   1
      Top             =   1950
      Width           =   1335
   End
   Begin GridEX20.GridEX grdData 
      Height          =   1848
      Left            =   60
      TabIndex        =   0
      Top             =   60
      Width           =   10215
      _ExtentX        =   18018
      _ExtentY        =   3254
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
      FormatStyle(1)  =   "frmACCS254.frx":0000
      FormatStyle(2)  =   "frmACCS254.frx":015C
      FormatStyle(3)  =   "frmACCS254.frx":020C
      FormatStyle(4)  =   "frmACCS254.frx":02C0
      FormatStyle(5)  =   "frmACCS254.frx":0398
      FormatStyle(6)  =   "frmACCS254.frx":0450
      FormatStyle(7)  =   "frmACCS254.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmACCS254.frx":0550
   End
End
Attribute VB_Name = "frmACCS254"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As ClsLockUI
Private Const MODULE_NAME As String = "frmACCS254"
Private Const SCREEN_ID As String = "ACCS254"
Private Const TITLE_NAME As String = "ข้อมูลรายละเอียดการนำส่งเงิน"
Private mCancel As Boolean

Private Enum COL
   CHK = 0
   SEND_BUDGET_YEAR
   TREASURY_RCP_DATE
   SEND_TREASURY_NO
   PAY_IN_DATE
   RO_DATE
   PAY_IN_NO
   DPS_INT_SEQ_NO
   DPS_INT_AMT
   BOOK_BANK_NO
   BOOK_BANK_NAME
   GF10_NO
   GF13_NO
   GF16_NO
   GF15_NO
   SEND_TREASURY_ID
   BOOK_BANK_ID
   RCP_ID
   count
End Enum

Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private mRevenueTypeId As String
Private mBudgetYear As String
Private mSendTreasuryId As String
Private mSelectArray As CgrdArray

Public Property Let pBudgetYear(sVal As String)
   mBudgetYear = sVal
End Property

Public Property Let pSendTreasuryId(sVal As String)
   mSendTreasuryId = sVal
End Property

Public Property Get pMArray() As CgrdArray
   Set pMArray = mCArray
End Property

Public Property Get Cancel() As Boolean
Cancel = mCancel
End Property

Public Property Let pRevenueTypeId(sVal As String)
   mRevenueTypeId = sVal
End Property

Public Property Get pRevenueTypeId() As String
   pRevenueTypeId = mRevenueTypeId
End Property

Public Property Set pSelectArray(val As CgrdArray)
   Set mSelectArray = val
End Property

Private Sub SelectData()
On Error GoTo ErrHandle
   mCancel = False
   Me.Hide
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectData")
   err.Raise gErrhandler.LastErrNo, "SelectData", gErrhandler.LastErrMsg
End Sub

Private Sub cmdCancel_Click()
   Me.Hide
End Sub

Private Sub cmdSelece_Click()
On Error GoTo ErrHandle
   Call SelectData
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSelece_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle

   Set mLock = New ClsLockUI
   Call mLock.Init(Me)
   
   If Not mLock.LockUI Then
      Exit Sub
   End If


   Call InitForm_Style(Me)
   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"
   mCancel = True
   Call initGrid
   Call LoadData
   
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

Private Sub initGrid()
On Error GoTo ErrHandle
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
      
      Call Grid_Init_Default(grdData, False, True, True)
      
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "", 1, jgexAlignCenter)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบฯ ที่เงินเข้าคลัง", 4, jgexAlignCenter)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เงินเข้ากระทรวงการคลัง", 5, jgexAlignCenter)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เอกสารนำส่ง", 4, jgexAlignLeft)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ Pay in", 3, jgexAlignCenter)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ RO", 3, jgexAlignCenter)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ Pay in", 4, jgexAlignLeft)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "งวดที่", 3, jgexAlignCenter)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ดอกเบี้ยของสมุดบัญชี", 6, jgexAlignRight)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่บัญชี", 5, jgexAlignLeft)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อสมุดบัญชี", 6, jgexAlignLeft)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ GF10", 4, jgexAlignCenter)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ GF13", 4, jgexAlignCenter)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ GF16", 4, jgexAlignCenter)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ GF15", 4, jgexAlignCenter)
           
      m_TotalWidth = 24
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

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim sData As String
   Dim i As Long
   Dim pCode As String
   Dim cls As clsPipeData
   Dim pData() As String
   
   LoadData = False
   cmdSelece.Enabled = False
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REVENUE_TYPE_ID", mRevenueTypeId) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "REC_COUNT", mSelectArray.ItemCount) Then GoTo BEFORE_EXIT
   For i = 1 To mSelectArray.ItemCount
      If Not SASDAddVar_Array(gSaSc, pSASD, "SEND_TREASURY_ID", mSelectArray(i, COL.SEND_TREASURY_ID), i - 1) Then GoTo BEFORE_EXIT
   Next i
   
   mCArray.Clear
   If Not CallService(gSaSc, "A2_LstDepositInterest", pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   RowCount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, ColumnPipe, RowCount, COL.count, rcode)
   Call cls.SetValue(COL.SEND_TREASURY_ID, "SEND_TREASURY_ID")
   Call cls.SetValue(COL.SEND_BUDGET_YEAR, "SEND_BUDGET_YEAR")
   Call cls.SetValue(COL.TREASURY_RCP_DATE, "TREASURY_RCP_DATE")
   Call cls.SetValue(COL.SEND_TREASURY_NO, "SEND_TREASURY_NO")
   Call cls.SetValue(COL.PAY_IN_DATE, "PAY_IN_DATE")
   Call cls.SetValue(COL.RO_DATE, "RO_DATE")
   Call cls.SetValue(COL.PAY_IN_NO, "PAY_IN_NO")
   Call cls.SetValue(COL.DPS_INT_SEQ_NO, "DPS_INT_SEQ_NO")
   Call cls.SetValue(COL.DPS_INT_AMT, "DPS_INT_AMT")
   Call cls.SetValue(COL.BOOK_BANK_ID, "BOOK_BANK_ID")
   Call cls.SetValue(COL.BOOK_BANK_NO, "BOOK_BANK_NO")
   Call cls.SetValue(COL.BOOK_BANK_NAME, "BOOK_BANK_NAME")
   Call cls.SetValue(COL.GF10_NO, "GF10_NO")
   Call cls.SetValue(COL.GF13_NO, "GF13_NO")
   Call cls.SetValue(COL.GF16_NO, "GF16_NO")
   Call cls.SetValue(COL.GF15_NO, "GF15_NO")
   Call cls.SetValue(COL.RCP_ID, "RCP_ID")
   
   For i = 0 To RowCount - 1
      ReDim pData(0 To COL.count) As String
      pData(COL.CHK) = 0
      pData(COL.SEND_TREASURY_ID) = cls.GetValue(COL.SEND_TREASURY_ID)
      pData(COL.SEND_BUDGET_YEAR) = cls.GetValue(COL.SEND_BUDGET_YEAR)
      pData(COL.TREASURY_RCP_DATE) = ThaiDate(cls.GetValue(COL.TREASURY_RCP_DATE))
      pData(COL.SEND_TREASURY_NO) = cls.GetValue(COL.SEND_TREASURY_NO)
      pData(COL.PAY_IN_DATE) = ThaiDate(cls.GetValue(COL.PAY_IN_DATE))
      pData(COL.RO_DATE) = ThaiDate(cls.GetValue(COL.RO_DATE))
      pData(COL.PAY_IN_NO) = cls.GetValue(COL.PAY_IN_NO)
      pData(COL.DPS_INT_SEQ_NO) = cls.GetValue(COL.DPS_INT_SEQ_NO)
      pData(COL.DPS_INT_AMT) = Format_Money(cls.GetValue(COL.DPS_INT_AMT))
      pData(COL.BOOK_BANK_ID) = cls.GetValue(COL.BOOK_BANK_ID)
      pData(COL.BOOK_BANK_NO) = cls.GetValue(COL.BOOK_BANK_NO)
      pData(COL.BOOK_BANK_NAME) = cls.GetValue(COL.BOOK_BANK_NAME)
      pData(COL.GF10_NO) = cls.GetValue(COL.GF10_NO)
      pData(COL.GF13_NO) = cls.GetValue(COL.GF13_NO)
      pData(COL.GF16_NO) = cls.GetValue(COL.GF16_NO)
      pData(COL.GF15_NO) = cls.GetValue(COL.GF15_NO)
      pData(COL.RCP_ID) = cls.GetValue(COL.RCP_ID)
      mCArray.Add pData
      
   Next i
   
   LoadData = True
   cmdSelece.Enabled = True
BEFORE_EXIT:
   mCGridEx.Rebind
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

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
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub ChkGrid()
On Error GoTo ErrHandle
   Dim i As Long
   Dim count As Long
   
   
   For i = 1 To mCArray.ItemCount
      If val(mCArray(i, COL.CHK)) <> 0 Then
         cmdSelece.Enabled = True
         GoTo BEFORE_EXIT
      End If
   Next i
   
   cmdSelece.Enabled = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChkGrid")
   err.Raise gErrhandler.LastErrNo, "ChkGrid", gErrhandler.LastErrMsg
End Sub


Private Sub grdData_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   
   If KeyCode <> 13 Then GoTo BEFORE_EXIT
      
   Call SelectData
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


