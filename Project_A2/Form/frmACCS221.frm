VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS221 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ข้อมูลเจ้าหนี้เงินประกันสัญญา [ACCS266]"
   ClientHeight    =   5220
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   9270
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5220
   ScaleWidth      =   9270
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   7950
      TabIndex        =   1
      Top             =   4770
      Width           =   1215
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   120
      TabIndex        =   0
      Top             =   4770
      Width           =   1215
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4710
      Left            =   90
      TabIndex        =   2
      Top             =   0
      Width           =   9075
      _ExtentX        =   16007
      _ExtentY        =   8308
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
      FormatStyle(1)  =   "frmACCS221.frx":0000
      FormatStyle(2)  =   "frmACCS221.frx":015C
      FormatStyle(3)  =   "frmACCS221.frx":020C
      FormatStyle(4)  =   "frmACCS221.frx":02C0
      FormatStyle(5)  =   "frmACCS221.frx":0398
      FormatStyle(6)  =   "frmACCS221.frx":0450
      FormatStyle(7)  =   "frmACCS221.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmACCS221.frx":0550
   End
End
Attribute VB_Name = "frmACCS221"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmACCS221"
Private Const SCREEN_ID = "ACCS221"
Private Const TITLE_NAME = "ข้อมูลการรับเงินประกันสัญญา / เงินหลักประกันสู้ราคาขายทอดตลาด"

Private Enum COL
   JR_BUDGET_YEAR
   BAIL_TYPE
   CREDITOR_NAME
   REF_DOC_NO
   CRT_AMT
   CRT_BAIL_ID
   CREDITOR_ID
   count
End Enum
Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private mLock As ClsLockUI
Private iMode As Enum_ScrMode

Private mCancel As Boolean
Private mBudgetYear As String
Private mCreditorId As String
Private mCrtBailId As String
Private mRevenueTypeId As String
Private mCrtBail As String

Public Property Let pRevenueTypeId(val As String)
    mRevenueTypeId = val
End Property

Public Property Get pCreditorId() As String
   pCreditorId = mCreditorId
End Property

Public Property Let pCreditorId(val As String)
   mCreditorId = val
End Property

Public Property Let pBudgetYear(val As String)
   mBudgetYear = val
End Property

Public Property Get pCrtBailId() As String
   pCrtBailId = mCrtBailId
End Property

Public Property Get pCancel() As Boolean
   pCancel = mCancel
End Property

Public Property Get pCrtBail() As String
   pCrtBail = mCrtBail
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

   If mRevenueTypeId = "15" Then
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบประมาณที่เงินเข้าคลัง", 4, jgexAlignCenter)
   Else
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบประมาณที่รับเงิน", 4, jgexAlignCenter)
   End If
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภท", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้ประกัน", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อ้างอิงสัญญา/ประกาศเลขที่", 4, jgexAlignLeft)
   
   If mRevenueTypeId = "15" Then
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ยึด", 3, jgexAlignRight)
   Else
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่รับ", 3, jgexAlignRight)
   End If
      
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
   mCreditorId = mCArray(grdData.row, COL.CREDITOR_ID)
   mCrtBailId = mCArray(grdData.row, COL.REF_DOC_NO)
   mCrtBail = mCArray(grdData.row, COL.CRT_BAIL_ID)
   mCancel = False
   Me.Hide
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectData")
   err.Raise gErrhandler.LastErrNo, "SelectData", gErrhandler.LastErrMsg
End Sub

Private Function A2_LstCreditorBail() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim cls As clsPipeData
Dim i As Integer
Dim pData() As String
Dim bailType As String
Dim sSrhOption As String

   cmdSelect.Enabled = False
   Select Case val(mRevenueTypeId)
      Case 8: bailType = "E"
      Case 9: bailType = "P"
      Case 10: bailType = "E"
   End Select
   
   If mRevenueTypeId = "15" Then
      sSrhOption = "F"
   Else
      sSrhOption = "R"
   End If

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CREDITOR_ID", mCreditorId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BAIL_TYPE", bailType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REVENUE_TYPE_ID", mRevenueTypeId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SRH_OPTION", sSrhOption) Then GoTo BEFORE_EXIT
   

   If Not modUtil.CallService(gSaSc, "A2_LstCreditorBail", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   RowCount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))
    
   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, ColumnPipe, RowCount, COL.count, rcode) Then GoTo BEFORE_EXIT
   Call cls.SetValue(COL.BAIL_TYPE, "BAIL_TYPE")
   Call cls.SetValue(COL.CREDITOR_NAME, "CREDITOR_NAME")
   Call cls.SetValue(COL.REF_DOC_NO, "REF_DOC_NO")
   Call cls.SetValue(COL.CRT_AMT, "CRT_AMT")
   Call cls.SetValue(COL.CRT_BAIL_ID, "CRT_BAIL_ID")
   Call cls.SetValue(COL.CREDITOR_ID, "CREDITOR_ID")
   Call cls.SetValue(COL.JR_BUDGET_YEAR, "JR_BUDGET_YEAR")

   For i = 1 To RowCount
      ReDim pData(0 To COL.count) As String
      pData(COL.BAIL_TYPE) = cls.GetValue(COL.BAIL_TYPE)
      pData(COL.CREDITOR_NAME) = cls.GetValue(COL.CREDITOR_NAME)
      pData(COL.REF_DOC_NO) = cls.GetValue(COL.REF_DOC_NO)
      pData(COL.CRT_AMT) = Format_Money(cls.GetValue(COL.CRT_AMT))
      pData(COL.CRT_BAIL_ID) = cls.GetValue(COL.CRT_BAIL_ID)
      pData(COL.CREDITOR_ID) = cls.GetValue(COL.CREDITOR_ID)
      pData(COL.JR_BUDGET_YEAR) = cls.GetValue(COL.JR_BUDGET_YEAR)
      
      mCArray.Add pData
   Next i
   
   cmdSelect.Enabled = True
   A2_LstCreditorBail = True
   
BEFORE_EXIT:
   mCGridEx.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_LstCreditorBail")
   err.Raise gErrhandler.LastErrNo, "A2_LstCreditorBail", gErrhandler.LastErrMsg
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
   
   If mRevenueTypeId = "15" Then
      Me.Caption = "ข้อมูลการยึดเงินประกันสัญญา / เงินหลักประกันสู้ราคาขายทอดตลาด" & " [" & SCREEN_ID & "]"
   Else
      Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"
   End If
   
'   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"
   
   Call InitForm_Style(Me, True, True)
   Call initGrid
   Call A2_LstCreditorBail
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
