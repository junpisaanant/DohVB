VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS253 
   BackColor       =   &H80000014&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ข้อมูลเงินประกันตัวลูกจ้างยึดได้ [ACCS253]"
   ClientHeight    =   4305
   ClientLeft      =   105
   ClientTop       =   675
   ClientWidth     =   9510
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4305
   ScaleWidth      =   9510
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdSelece 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   90
      TabIndex        =   1
      Top             =   3850
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ออก"
      Height          =   375
      Left            =   8070
      TabIndex        =   2
      Top             =   3850
      Width           =   1335
   End
   Begin GridEX20.GridEX grdData 
      Height          =   3744
      Left            =   90
      TabIndex        =   0
      Top             =   90
      Width           =   9315
      _ExtentX        =   16431
      _ExtentY        =   6615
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
      FormatStyle(1)  =   "frmACCS253.frx":0000
      FormatStyle(2)  =   "frmACCS253.frx":015C
      FormatStyle(3)  =   "frmACCS253.frx":020C
      FormatStyle(4)  =   "frmACCS253.frx":02C0
      FormatStyle(5)  =   "frmACCS253.frx":0398
      FormatStyle(6)  =   "frmACCS253.frx":0450
      FormatStyle(7)  =   "frmACCS253.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmACCS253.frx":0550
   End
End
Attribute VB_Name = "frmACCS253"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As ClsLockUI
Private Const MODULE_NAME As String = "frmACCS253"
Private Const SCREEN_ID As String = "ACCS253"
Private Const TITLE_NAME As String = "ข้อมูลเงินประกันตัวลูกจ้างยึดได้"
Private mCancel As Boolean

Private Enum COL_EMP
   CHK = 0
   EMP_BUDGET_YEAR
   EMP_BAIL_RE_DATE
   RCP_NO
   Description
   EMP_AMT
   STATUS_DESC
   Card_ID
   EMP_BAIL_RE_ID
   RCP_ID
   detail
   CHEQUE_ID
   TRANS_FLAG
   count
End Enum

Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private mSelectArray As CgrdArray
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
   pCancel = mCancel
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

Private Sub ChkGrid()
On Error GoTo ErrHandle
   Dim i As Long
   Dim count As Long
   
   
   For i = 1 To mCArray.ItemCount
      If val(mCArray(i, COL_EMP.CHK)) <> 0 Then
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
Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, True, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบฯ ที่ยึด", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ยึดเงินประกัน", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อ้างอิงใบเสร็จรับเงินเลขที่", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายละเอียด", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะการนำฝาก", 3, jgexAlignLeft)
   
   m_TotalWidth = 21
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   
   Call mCArray.Init(COL_EMP.count)
      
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
Dim i As Long
Dim pData() As String

   cmdSelece.Enabled = A2_LstEmployeeBRForSend
   Call ChkGrid
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function


Private Sub grdData_Click()
On Error GoTo ErrHandle
   If grdData.row < 1 Or mCArray.ItemCount <= 0 Then GoTo BEFORE_EXIT
   Call mCGridEx.RefreshRowIndex(grdData.row)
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


Private Sub grdData_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   
   If KeyCode <> vbKeyReturn Then GoTo BEFORE_EXIT
      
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


Private Function A2_LstEmployeeBRForSend() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim sData As String
   Dim i As Long
   Dim pCode As String
   Dim cls As clsPipeData
   Dim pData() As String
   
   A2_LstEmployeeBRForSend = False
   pSASD = gSaSc.SASDAlloc
   mCArray.Clear
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   

   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REC_COUNT", mSelectArray.ItemCount) Then GoTo BEFORE_EXIT
   For i = 1 To mSelectArray.ItemCount
      If Not SASDAddVar_Array(gSaSc, pSASD, "EMP_BAIL_RE_ID", mSelectArray(i, COL_EMP.EMP_BAIL_RE_ID), i - 1) Then GoTo BEFORE_EXIT
   Next i
   
   If Not CallService(gSaSc, "A2_LstEmployeeBRForSend", pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT



   RowCount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))
   Set cls = New clsPipeData

   Call cls.Init(gSaSc, ColumnPipe, RowCount, COL_EMP.count, rcode)

   Call cls.SetValue(COL_EMP.EMP_BUDGET_YEAR, "EMP_BUDGET_YEAR")
   Call cls.SetValue(COL_EMP.EMP_BAIL_RE_DATE, "EMP_BAIL_RE_DATE")
   Call cls.SetValue(COL_EMP.RCP_NO, "RCP_NO")
   Call cls.SetValue(COL_EMP.detail, "DETAIL")
   Call cls.SetValue(COL_EMP.EMP_AMT, "EMP_AMT")
   Call cls.SetValue(COL_EMP.Card_ID, "CARD_ID")
   Call cls.SetValue(COL_EMP.EMP_BAIL_RE_ID, "EMP_BAIL_RE_ID")
   Call cls.SetValue(COL_EMP.RCP_ID, "RCP_ID")
   Call cls.SetValue(COL_EMP.CHEQUE_ID, "CHEQUE_ID")
   Call cls.SetValue(COL_EMP.TRANS_FLAG, "TRANS_FLAG")
   
   For i = 0 To RowCount - 1
      ReDim pData(0 To COL_EMP.count) As String
      pData(COL_EMP.CHK) = 0
      pData(COL_EMP.EMP_BUDGET_YEAR) = cls.GetValue(COL_EMP.EMP_BUDGET_YEAR)
      pData(COL_EMP.EMP_BAIL_RE_DATE) = ThaiDate(cls.GetValue(COL_EMP.EMP_BAIL_RE_DATE))
      pData(COL_EMP.RCP_NO) = cls.GetValue(COL_EMP.RCP_NO)
      pData(COL_EMP.detail) = cls.GetValue(COL_EMP.detail)
      pData(COL_EMP.EMP_AMT) = Format_Money(cls.GetValue(COL_EMP.EMP_AMT))
      pData(COL_EMP.Card_ID) = cls.GetValue(COL_EMP.Card_ID)
      pData(COL_EMP.EMP_BAIL_RE_ID) = cls.GetValue(COL_EMP.EMP_BAIL_RE_ID)
      pData(COL_EMP.RCP_ID) = cls.GetValue(COL_EMP.RCP_ID)
      pData(COL_EMP.CHEQUE_ID) = cls.GetValue(COL_EMP.CHEQUE_ID)
      pData(COL_EMP.TRANS_FLAG) = cls.GetValue(COL_EMP.TRANS_FLAG)
      pData(COL_EMP.Description) = pData(COL_EMP.detail) & " (" & Format_CardID(pData(COL_EMP.Card_ID)) & ")"
      
      If pData(COL_EMP.TRANS_FLAG) = "Y" Then
         pData(COL_EMP.STATUS_DESC) = "นำฝากแล้ว"
      Else
         pData(COL_EMP.STATUS_DESC) = "ยังไม่นำฝาก"
      End If

      mCArray.Add pData
      
   Next i
   
   
   A2_LstEmployeeBRForSend = True
BEFORE_EXIT:
   mCGridEx.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_LstEmployeeBRForSend")
   err.Raise gErrhandler.LastErrNo, "A2_LstEmployeeBRForSend", gErrhandler.LastErrMsg
End Function

