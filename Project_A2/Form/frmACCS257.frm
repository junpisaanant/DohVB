VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS257 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "ข้อมูลรายละเอียดการนำส่งเงินค่าเช่ารับล่วงหน้า"
   ClientHeight    =   3570
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   9150
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3570
   ScaleWidth      =   9150
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ออก"
      Height          =   375
      Left            =   7860
      TabIndex        =   1
      Top             =   3120
      Width           =   1215
   End
   Begin VB.CommandButton cmdSelece 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   60
      TabIndex        =   0
      Top             =   3120
      Width           =   1215
   End
   Begin GridEX20.GridEX grdData 
      Height          =   3000
      Left            =   60
      TabIndex        =   2
      Top             =   30
      Width           =   9015
      _ExtentX        =   15901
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
      FormatStyle(1)  =   "frmACCS257.frx":0000
      FormatStyle(2)  =   "frmACCS257.frx":015C
      FormatStyle(3)  =   "frmACCS257.frx":020C
      FormatStyle(4)  =   "frmACCS257.frx":02C0
      FormatStyle(5)  =   "frmACCS257.frx":0398
      FormatStyle(6)  =   "frmACCS257.frx":0450
      FormatStyle(7)  =   "frmACCS257.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmACCS257.frx":0550
   End
End
Attribute VB_Name = "frmACCS257"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As ClsLockUI
Private Const MODULE_NAME As String = "frmACCS257"
Private Const SCREEN_ID As String = "ACCS257"
Private Const TITLE_NAME As String = "ข้อมูลรายละเอียดการนำส่งเงินรายได้ค่าเช่ารับล่วงหน้า"
Private mCancel As Boolean

Private Enum COL
   R_CHK = 0
   R_RENT_BUDGET_YEAR
   R_RENT_YEAR_MONTH
   R_SEND_BUDGET_YEAR
   R_TREASURY_RCP_DATE
   R_SEND_TREASURY_NO
   R_PAY_IN_DATE
   R_RO_DATE
   R_PAY_IN_NO
   R_BUDGET_YEAR
   R_RCP_NO
   R_RCP_DESC
   R_RCP_AMT
   R_MAP_AMT
   R_REMAIN_AMT
   R_SEND_TREASURY_ID
   R_RCP_ID
   R_COUNT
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

'Public Property Let pRevenueTypeId(sVal As String)
'   mRevenueTypeId = sVal
'End Property
'
'Public Property Get pRevenueTypeId() As String
'   pRevenueTypeId = mRevenueTypeId
'End Property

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
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่าของปีงบฯ", 3, jgexAlignCenter)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่าประจำเดือน / ปี", 4, jgexAlignLeft)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบฯ ที่เงินเข้าคลัง", 4, jgexAlignCenter)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เงินเข้ากระทรวงการคลัง", 5, jgexAlignCenter)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เอกสารนำส่ง", 5, jgexAlignCenter)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ Pay in", 3, jgexAlignCenter)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ RO", 3, jgexAlignCenter)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ Pay in", 5, jgexAlignCenter)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบประมาณที่ได้รับเงิน", 5, jgexAlignCenter)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบเสร็จรับเงิน", 5, jgexAlignCenter)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายละเอียด", 6, jgexAlignLeft)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่นำส่ง", 5, jgexAlignRight)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ Mapping แล้ว", 5, jgexAlignRight)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินคงเหลือ", 5, jgexAlignRight)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสอ้างอิงการนำส่งเงิน", 0, jgexAlignLeft, , , False)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสอ้างอิงใบเสร็จรับเงิน", 0, jgexAlignCenter, , , False)

         m_TotalWidth = 21
'      Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "", 1, jgexAlignCenter)
          
      Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
      Call mCArray.Init(COL.R_COUNT)
        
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
      
   If Not SASDAddVar(gSaSc, pSASD, "REC_COUNT", mSelectArray.ItemCount) Then GoTo BEFORE_EXIT
   For i = 1 To mSelectArray.ItemCount
      If Not SASDAddVar_Array(gSaSc, pSASD, "RCP_ID", mSelectArray(i, COL.R_RCP_ID), i - 1) Then GoTo BEFORE_EXIT
   Next i
   
   mCArray.Clear
   If Not CallService(gSaSc, "A2_LstRentForword", pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   RowCount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, ColumnPipe, RowCount, COL.R_COUNT, rcode)
   Call cls.SetValue(COL.R_SEND_TREASURY_NO, "R_SEND_TREASURY_NO")
   Call cls.SetValue(COL.R_PAY_IN_DATE, "R_PAY_IN_DATE")
   Call cls.SetValue(COL.R_PAY_IN_NO, "R_PAY_IN_NO")
   Call cls.SetValue(COL.R_RCP_NO, "R_RCP_NO")
   Call cls.SetValue(COL.R_RCP_DESC, "R_RCP_DESC")
   Call cls.SetValue(COL.R_RCP_AMT, "R_RCP_AMT")
   Call cls.SetValue(COL.R_MAP_AMT, "R_MAP_AMT")
   Call cls.SetValue(COL.R_REMAIN_AMT, "R_REMAIN_AMT")
   Call cls.SetValue(COL.R_SEND_TREASURY_ID, "R_SEND_TREASURY_ID")
   Call cls.SetValue(COL.R_RCP_ID, "R_RCP_ID")
   Call cls.SetValue(COL.R_RENT_YEAR_MONTH, "R_RENT_YEAR_MONTH")
   Call cls.SetValue(COL.R_RENT_BUDGET_YEAR, "R_RENT_BUDGET_YEAR")
   Call cls.SetValue(COL.R_SEND_BUDGET_YEAR, "R_SEND_BUDGET_YEAR")
   Call cls.SetValue(COL.R_BUDGET_YEAR, "R_BUDGET_YEAR")
   Call cls.SetValue(COL.R_TREASURY_RCP_DATE, "R_TREASURY_RCP_DATE")
   Call cls.SetValue(COL.R_RO_DATE, "R_RO_DATE")
   
   For i = 0 To RowCount - 1
      ReDim pData(0 To COL.R_COUNT) As String
      pData(COL.R_CHK) = 0
      pData(COL.R_SEND_TREASURY_NO) = cls.GetValue(COL.R_SEND_TREASURY_NO)
      pData(COL.R_PAY_IN_DATE) = ThaiDate(cls.GetValue(COL.R_PAY_IN_DATE))
      pData(COL.R_PAY_IN_NO) = cls.GetValue(COL.R_PAY_IN_NO)
      pData(COL.R_RCP_NO) = cls.GetValue(COL.R_RCP_NO)
      pData(COL.R_RCP_DESC) = cls.GetValue(COL.R_RCP_DESC)
      pData(COL.R_RCP_AMT) = Format_Money(cls.GetValue(COL.R_RCP_AMT))
      pData(COL.R_MAP_AMT) = Format_Money(cls.GetValue(COL.R_MAP_AMT))
      pData(COL.R_REMAIN_AMT) = Format_Money(cls.GetValue(COL.R_REMAIN_AMT))
      pData(COL.R_SEND_TREASURY_ID) = cls.GetValue(COL.R_SEND_TREASURY_ID)
      pData(COL.R_RCP_ID) = cls.GetValue(COL.R_RCP_ID)
      pData(COL.R_RENT_YEAR_MONTH) = cls.GetValue(COL.R_RENT_YEAR_MONTH)
      pData(COL.R_RENT_BUDGET_YEAR) = cls.GetValue(COL.R_RENT_BUDGET_YEAR)
      pData(COL.R_SEND_BUDGET_YEAR) = cls.GetValue(COL.R_SEND_BUDGET_YEAR)
      pData(COL.R_BUDGET_YEAR) = cls.GetValue(COL.R_BUDGET_YEAR)
      pData(COL.R_TREASURY_RCP_DATE) = ThaiDate(cls.GetValue(COL.R_TREASURY_RCP_DATE))
      pData(COL.R_RO_DATE) = ThaiDate(cls.GetValue(COL.R_RO_DATE))
      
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
      If val(mCArray(i, COL.R_CHK)) <> 0 Then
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



