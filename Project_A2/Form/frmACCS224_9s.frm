VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS224_9s 
   BackColor       =   &H00FFFFFF&
   Caption         =   "ข้อมูลการขอเบิกเงินค่าจ้าง [ACCS224_9s]"
   ClientHeight    =   5145
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   9150
   LinkTopic       =   "Form1"
   ScaleHeight     =   5145
   ScaleWidth      =   9150
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   30
      TabIndex        =   2
      Top             =   4710
      Width           =   1215
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   7890
      TabIndex        =   1
      Top             =   4710
      Width           =   1215
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4620
      Left            =   30
      TabIndex        =   0
      Top             =   30
      Width           =   9075
      _ExtentX        =   16007
      _ExtentY        =   8149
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
      FormatStyle(1)  =   "frmACCS224_9s.frx":0000
      FormatStyle(2)  =   "frmACCS224_9s.frx":015C
      FormatStyle(3)  =   "frmACCS224_9s.frx":020C
      FormatStyle(4)  =   "frmACCS224_9s.frx":02C0
      FormatStyle(5)  =   "frmACCS224_9s.frx":0398
      FormatStyle(6)  =   "frmACCS224_9s.frx":0450
      FormatStyle(7)  =   "frmACCS224_9s.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmACCS224_9s.frx":0550
   End
End
Attribute VB_Name = "frmACCS224_9s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmACCS224_9s"
Private Const SCREEN_ID = "ACCS224_9s"
Private Const TITLE_NAME = "ข้อมูลการขอเบิกเงินค่าจ้าง"


Private Enum COL
   REQ_DATE
   REQ_NO
   PV_NO
   REQ_NAME
   REQ_AMT
   REQ_ID
   count
End Enum
Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private mLock As ClsLockUI
Private iMode As Enum_ScrMode

Private mCancel As Boolean
Private mReqMonth As String
Private mReqYear As String
Private mBudgetYear As String
Private mReqId As String
Private mReqNo As String
Private mReqAmt As String

Public Property Let pReqMonth(val As String)
    mReqMonth = val
End Property

Public Property Let pReqYear(val As String)
   mReqYear = val
End Property

Public Property Let pBudgetYear(val As String)
    mBudgetYear = val
End Property

Public Property Get pReqId() As String
   pReqId = mReqId
End Property

Public Property Get pReqNo() As String
   pReqNo = mReqNo
End Property

Public Property Get pReqAmt() As String
   pReqAmt = mReqAmt
End Property

Public Property Get pCancel() As Boolean
   pCancel = mCancel
End Property


Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ฏีกา", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ฎีกา", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อ้างอิงใบสำคัญจ่ายเลขที่", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จ่ายให้", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสอ้างอิงฎีกา", 3, jgexAlignRight, , , False)

   m_TotalWidth = 21
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 350)

   Call mCArray.Init(COL.count)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = False
   grdData.ColumnAutoResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SelectData()
On Error GoTo ErrHandle

   If grdData.row < 1 Or mCArray.ItemCount <= 0 Then GoTo BEFORE_EXIT
   mReqId = mCArray(grdData.row, COL.REQ_ID)
   mReqNo = mCArray(grdData.row, COL.REQ_NO)
   mReqAmt = mCArray(grdData.row, COL.REQ_AMT)
   mCancel = False
   Me.Hide

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectData")
   err.Raise gErrhandler.LastErrNo, "SelectData", gErrhandler.LastErrMsg
End Sub

Private Function A2_LstEmpRequest() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim cls As clsPipeData
Dim i As Integer
Dim pData() As String

   cmdSelect.Enabled = False
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REQ_MONTH", mReqMonth) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REQ_YEAR", mReqYear) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "A2_LstEmpRequest", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   RowCount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))
 
   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, ColumnPipe, RowCount, COL.count, rcode) Then GoTo BEFORE_EXIT
   Call cls.SetValue(COL.REQ_DATE, "REQ_DATE ")
   Call cls.SetValue(COL.REQ_NO, "REQ_NO")
   Call cls.SetValue(COL.PV_NO, "PV_NO")
   Call cls.SetValue(COL.REQ_NAME, "REQ_NAME")
   Call cls.SetValue(COL.REQ_AMT, "REQ_AMT")
   Call cls.SetValue(COL.REQ_ID, "REQ_ID")


   For i = 1 To RowCount
      ReDim pData(0 To COL.count) As String
      pData(COL.REQ_DATE) = ThaiDate(cls.GetValue(COL.REQ_DATE))
      pData(COL.REQ_NO) = cls.GetValue(COL.REQ_NO)
      pData(COL.PV_NO) = cls.GetValue(COL.PV_NO)
      pData(COL.REQ_NAME) = cls.GetValue(COL.REQ_NAME)
      pData(COL.REQ_AMT) = Format_Money(cls.GetValue(COL.REQ_AMT))
      pData(COL.REQ_ID) = cls.GetValue(COL.REQ_ID)

      mCArray.Add pData
   Next i
   cmdSelect.Enabled = True
   A2_LstEmpRequest = True

BEFORE_EXIT:
   mCGridEx.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_LstEmpRequest")
   err.Raise gErrhandler.LastErrNo, "A2_LstEmpRequest", gErrhandler.LastErrMsg
End Function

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
   Set mLock = New ClsLockUI
   Call mLock.Init(Me)

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray

   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"

   Call InitForm_Style(Me, True, True)
   Call initGrid
   Call A2_LstEmpRequest
   mCancel = True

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

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCArray = Nothing
   Set mCGridEx = Nothing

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



