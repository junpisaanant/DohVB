VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS248 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ข้อมูลเจ้าหนี้เงินประกันสัญญา [ACCS266]"
   ClientHeight    =   5325
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   9270
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5325
   ScaleWidth      =   9270
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   7950
      TabIndex        =   1
      Top             =   4860
      Width           =   1215
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   120
      TabIndex        =   0
      Top             =   4860
      Width           =   1215
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4710
      Left            =   90
      TabIndex        =   2
      Top             =   90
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
      FormatStyle(1)  =   "frmACCS248.frx":0000
      FormatStyle(2)  =   "frmACCS248.frx":015C
      FormatStyle(3)  =   "frmACCS248.frx":020C
      FormatStyle(4)  =   "frmACCS248.frx":02C0
      FormatStyle(5)  =   "frmACCS248.frx":0398
      FormatStyle(6)  =   "frmACCS248.frx":0450
      FormatStyle(7)  =   "frmACCS248.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmACCS248.frx":0550
   End
End
Attribute VB_Name = "frmACCS248"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmACCS248"
Private Const SCREEN_ID = "ACCS248"
Private Const TITLE_NAME = "ข้อมูลการยึดเงินประกันตัวลูกจ้าง"


Private Enum COL
   seq
   FULL_NAME
   Pos_Name
   SEND_AMT
   Card_ID
   
   EMP_BAIL_ID
   
   count
   
End Enum
Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private mLock As ClsLockUI
Private iMode As Enum_ScrMode

Private mCancel As Boolean
Private mBudgetYear As String
Private mCreditorId As String
Private mEmpBailId As String
Private mRevenueTypeId As String

Public Property Let pRevenueTypeId(val As String)
    mRevenueTypeId = val
End Property

Public Property Let pCreditorId(val As String)
   mCreditorId = val
End Property

Public Property Let pBudgetYear(val As String)
   mBudgetYear = val
End Property

Public Property Get pEmpBailId() As String
   pEmpBailId = mEmpBailId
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

   Call Grid_Init_Default(grdData, True, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อลูกจ้าง / พนักงานราชการ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ตำแหน่ง", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินประกัน", 3, jgexAlignRight)
   
   
   m_TotalWidth = 12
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
   
   mEmpBailId = mCArray(grdData.row, COL.EMP_BAIL_ID)
   mCancel = False
   Me.Hide
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectData")
   err.Raise gErrhandler.LastErrNo, "SelectData", gErrhandler.LastErrMsg
End Sub

Private Function A2_LstEmployeeBail() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim cls As clsPipeData
Dim i As Integer
Dim pData() As String
Dim sSrhOption As String

   cmdSelect.Enabled = False
      
   If mRevenueTypeId = "16" Then
      sSrhOption = "F"
   Else
      sSrhOption = "R"
   End If
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.org_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SRH_OPTION", sSrhOption) Then GoTo BEFORE_EXIT
   

   If Not modUtil.CallService(gSaSc, "A2_LstEmployeeBail", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   RowCount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))
    
   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, ColumnPipe, RowCount, COL.count, rcode) Then GoTo BEFORE_EXIT

   Call cls.SetValue(COL.EMP_BAIL_ID, "EMP_BAIL_ID")
   Call cls.SetValue(COL.FULL_NAME, "EMP_NAME")
   Call cls.SetValue(COL.Pos_Name, "POS_NAME")
   Call cls.SetValue(COL.SEND_AMT, "SEND_AMT")
   Call cls.SetValue(COL.Card_ID, "CARD_ID")
   
   For i = 1 To RowCount
      ReDim pData(0 To COL.count) As String
      pData(COL.seq) = i
      pData(COL.EMP_BAIL_ID) = cls.GetValue(COL.EMP_BAIL_ID)
      pData(COL.Pos_Name) = cls.GetValue(COL.Pos_Name)
      pData(COL.Card_ID) = cls.GetValue(COL.Card_ID)
      pData(COL.SEND_AMT) = Format_Money(cls.GetValue(COL.SEND_AMT))
      pData(COL.FULL_NAME) = cls.GetValue(COL.FULL_NAME)
      
      mCArray.Add pData
   Next i
   cmdSelect.Enabled = True
   A2_LstEmployeeBail = True
   
BEFORE_EXIT:
   mCGridEx.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_LstEmployeeBail")
   err.Raise gErrhandler.LastErrNo, "A2_LstEmployeeBail", gErrhandler.LastErrMsg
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
   
   If mRevenueTypeId = "16" Then
      Me.Caption = "ข้อมูลการยึดเงินประกันตัวลูกจ้าง" & " [" & SCREEN_ID & "]"
   Else
      Me.Caption = "ข้อมูลการรับเงินประกันตัวลูกจ้าง" & " [" & SCREEN_ID & "]"
   End If
   
'   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"
   
   Call InitForm_Style(Me, True, True)
   Call initGrid
   Call A2_LstEmployeeBail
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
