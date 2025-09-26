VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS224d 
   BackColor       =   &H80000014&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Form1"
   ClientHeight    =   4425
   ClientLeft      =   105
   ClientTop       =   675
   ClientWidth     =   7095
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4425
   ScaleWidth      =   7095
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdSelece 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   90
      TabIndex        =   1
      Top             =   3960
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ออก"
      Height          =   375
      Left            =   5640
      TabIndex        =   2
      Top             =   3960
      Width           =   1335
   End
   Begin GridEX20.GridEX grdData 
      Height          =   3765
      Left            =   90
      TabIndex        =   0
      Top             =   90
      Width           =   6885
      _ExtentX        =   12144
      _ExtentY        =   6641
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
      FormatStyle(1)  =   "frmACCS224d.frx":0000
      FormatStyle(2)  =   "frmACCS224d.frx":015C
      FormatStyle(3)  =   "frmACCS224d.frx":020C
      FormatStyle(4)  =   "frmACCS224d.frx":02C0
      FormatStyle(5)  =   "frmACCS224d.frx":0398
      FormatStyle(6)  =   "frmACCS224d.frx":0450
      FormatStyle(7)  =   "frmACCS224d.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmACCS224d.frx":0550
   End
End
Attribute VB_Name = "frmACCS224d"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As ClsLockUI
Private Const MODULE_NAME As String = "frmACCS224d"
Private Const SCREEN_ID As String = "ACCS224d"
Private Const TITLE_NAME As String = "ข้อมูลประเภทรายรับ"
Private mCancel As Boolean

Private Enum COL
   seq = 0
   REVENUE_TYPE_NAME
   REVENUE_TYPE_ID
   VAT_FLAG
   SEND_FLAG
   VAT_PERCENT
   count
End Enum

Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private mDocTypeCode As String
Private mDocTypeName As String
Private mRefDocType As String
Private mRevenueTypeId As String
Private mBudgetYear As String
Private mVatFlag As String
Private mSendFlag As String
Private mVatPercent As String
Private mServiceOption As String
Private mOrgId As String

Public Property Let pOrgId(sVal As String)
   mOrgId = sVal
End Property
Public Property Let pSendFlag(sVal As String)
   mSendFlag = sVal
End Property
Public Property Let pServiceOption(val As String)
   mServiceOption = val
End Property
Public Property Let pBudgetYear(val As String)
   mBudgetYear = val
End Property

Public Property Get Cancel() As Boolean
Cancel = mCancel
End Property
Public Property Get pVatPercent() As String
   pVatPercent = mVatPercent
End Property
Public Property Get pVatFlag() As String
   pVatFlag = mVatFlag
End Property
Public Property Get pSendFlag() As String
   pSendFlag = mSendFlag
End Property
Public Property Get pRevenueTypeId() As String
   pRevenueTypeId = mRevenueTypeId
End Property

Public Property Get pRefDocType() As String
   pRefDocType = mRefDocType
End Property
Public Property Get pDocTypeName() As String
   pDocTypeName = mDocTypeName
End Property
Public Property Get pDocTypeCode() As String
   pDocTypeCode = mDocTypeCode
End Property

Public Sub SelecteByTypeID(ByVal RevTypeId As String)
On Error GoTo ErrHandle
   
   Dim iRow As Long
   If mCArray Is Nothing Then GoTo BEFORE_EXIT
   
   iRow = mCArray.FindItem(COL.REVENUE_TYPE_ID, RevTypeId)
   If iRow > 0 Then
      mDocTypeName = mCArray(iRow, COL.REVENUE_TYPE_NAME)
      mRevenueTypeId = RevTypeId
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelecteByTypeID")
   err.Raise gErrhandler.LastErrNo, "SelecteByTypeID", gErrhandler.LastErrMsg
End Sub



Private Sub SelectData()
On Error GoTo ErrHandle
   mCancel = False
   
   mDocTypeName = mCArray(grdData.row, COL.REVENUE_TYPE_NAME)
   mRevenueTypeId = mCArray(grdData.row, COL.REVENUE_TYPE_ID)
   mVatFlag = mCArray(grdData.row, COL.VAT_FLAG)
   mVatPercent = mCArray(grdData.row, COL.VAT_PERCENT)
   mSendFlag = mCArray(grdData.row, COL.SEND_FLAG)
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

   Call Grid_Init_Default(grdData, True, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อประเภทรายรับ", 8, jgexAlignLeft)

   m_TotalWidth = 9
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   
   Call mCArray.Init(COL.count)
      
   Call mCGridEx.InitObject(grdData, mCArray, , False)




   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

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

   cmdSelece.Enabled = A2_LstRevenueTypeForRcp
      
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function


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


Private Function A2_LstRevenueTypeForRcp() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim sData As String
   Dim i As Long
   Dim pCode As String
   Dim cls As clsPipeData
   Dim pData() As String
   Dim count As Long
   
   A2_LstRevenueTypeForRcp = False
   pSASD = gSaSc.SASDAlloc
   mCArray.Clear
   
   If mOrgId = "" Then
      mOrgId = gUser.ORG_ID
   End If
   
   If mServiceOption = "" Then mServiceOption = "1"
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "PAGE_OPTION", "2") Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mOrgId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SRH_OPTION", mServiceOption) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SEND_FLAG", mSendFlag) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "A2_LstRevenueTypeForRcp", pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT



   RowCount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))
   Set cls = New clsPipeData

   If Not cls.Init(gSaSc, ColumnPipe, RowCount, COL.count, rcode) Then
      GoTo BEFORE_EXIT
   End If

   Call cls.SetValue(COL.REVENUE_TYPE_NAME, "REVENUE_TYPE_NAME")
   Call cls.SetValue(COL.REVENUE_TYPE_ID, "REVENUE_TYPE_ID")
   Call cls.SetValue(COL.VAT_FLAG, "VAT_TYPE")
   Call cls.SetValue(COL.SEND_FLAG, "SEND_FLAG")
   Call cls.SetValue(COL.VAT_PERCENT, "VAT_PERCENT")
   count = 1
   For i = 0 To RowCount - 1
      ReDim pData(0 To COL.count) As String
      pData(COL.seq) = count
      pData(COL.REVENUE_TYPE_NAME) = cls.GetValue(COL.REVENUE_TYPE_NAME)
      pData(COL.REVENUE_TYPE_ID) = cls.GetValue(COL.REVENUE_TYPE_ID)
      pData(COL.VAT_FLAG) = cls.GetValue(COL.VAT_FLAG)
      pData(COL.SEND_FLAG) = cls.GetValue(COL.SEND_FLAG)
      pData(COL.VAT_PERCENT) = cls.GetValue(COL.VAT_PERCENT)

      mCArray.Add pData
      count = count + 1
      
   Next i
   
   
   A2_LstRevenueTypeForRcp = True
BEFORE_EXIT:
   mCGridEx.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_LstRevenueTypeForRcp")
   err.Raise gErrhandler.LastErrNo, "A2_LstRevenueTypeForRcp", gErrhandler.LastErrMsg
End Function

