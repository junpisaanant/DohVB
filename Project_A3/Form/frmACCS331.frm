VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS331 
   BackColor       =   &H80000014&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ข้อมูลประเภทเงินที่ขอถอนคืน"
   ClientHeight    =   6525
   ClientLeft      =   105
   ClientTop       =   675
   ClientWidth     =   7455
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6525
   ScaleWidth      =   7455
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   5910
      TabIndex        =   1
      Top             =   6075
      Width           =   1335
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   150
      TabIndex        =   0
      Top             =   6075
      Width           =   1335
   End
   Begin GridEX20.GridEX grdData 
      Height          =   5865
      Left            =   150
      TabIndex        =   2
      Top             =   120
      Width           =   7095
      _ExtentX        =   12515
      _ExtentY        =   10345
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
      FormatStyle(1)  =   "frmACCS331.frx":0000
      FormatStyle(2)  =   "frmACCS331.frx":00E0
      FormatStyle(3)  =   "frmACCS331.frx":023C
      FormatStyle(4)  =   "frmACCS331.frx":02EC
      FormatStyle(5)  =   "frmACCS331.frx":03A0
      FormatStyle(6)  =   "frmACCS331.frx":0478
      FormatStyle(7)  =   "frmACCS331.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmACCS331.frx":0550
   End
End
Attribute VB_Name = "frmACCS331"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmACCS331"
Private Const SCREEN_ID = "ACCS331"
Private Const TITLE_NAME = "ข้อมูลประเภทเงินที่ขอถอนคืน"

Private Enum GCOL
   C_REVENUE_TYPE_CODE
   C_REVENUE_TYPE_NAME
   C_REVENUE_TYPE_ID
   C_COUNT
End Enum

Private mCGridEX As CGridEX
Private mCArray As CgrdArray

Private mSelected As Boolean
Private mRevenueTypeID As String
Private mRevenueTypeCode As String
Private mRevenueTypeName As String
Private mLock As clsLockUI

'###############################################
'##                                              Property                                                    ##
'###############################################

Public Property Get P_SELECTED() As Boolean
   P_SELECTED = mSelected
End Property

Public Property Get P_REVENUE_TYPE_ID() As String
   P_REVENUE_TYPE_ID = mRevenueTypeID
End Property

Public Property Get P_REVENUE_TYPE_CODE() As String
   P_REVENUE_TYPE_CODE = mRevenueTypeCode
End Property

Public Property Get P_REVENUE_TYPE_NAME() As String
   P_REVENUE_TYPE_NAME = mRevenueTypeName
End Property


'###############################################
'##                                          Form Event                                                  ##
'###############################################

Private Sub Form_Load()
On Error GoTo ErrHandle
   
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call InitialGrid
   Call SetControlProperty
   Call SetTabIndex
   Call InitialData
   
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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set mLock = Nothing
   Set mCArray = Nothing
   Set mCGridEX = Nothing
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


'###############################################
'##                                Command Button Event                                    ##
'###############################################

Private Sub cmdChoose_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ChooseClick

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdChoose_Click")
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

'###############################################
'##                                     Common Event                                               ##
'###############################################

Private Sub grdData_DblClick()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ChooseClick
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


'###############################################
'##                                         Sub & Function                                            ##
'###############################################

Private Sub InitialGrid()
On Error GoTo ErrHandle
   
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, True, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสประเภทรายรับ", 30, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อประเภทรายรับ", 70, jgexAlignLeft)

   m_TotalWidth = 100

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.Init(GCOL.C_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialGrid")
   Err.Raise gErrhandler.LastErrNo, "InitialGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle
   
   Dim index As Integer
   
   index = 0
   grdData.TabIndex = index
   index = index + 1
   cmdChoose.TabIndex = index
   index = index + 1
   cmdExit.TabIndex = index
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub SetControlProperty()
On Error GoTo ErrHandle
   
   Call ResetControlProperty(Me)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetControlProperty")
   Err.Raise gErrhandler.LastErrNo, "SetControlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub InitialData()
On Error GoTo ErrHandle
   
   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"
   Call InitForm_Style(Me)
   
   mSelected = False
   cmdChoose.Enabled = False
   
   If Not ListRevenueType Then
      GoTo BEFORE_EXIT
   End If
   
   cmdChoose.Enabled = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialData")
   Err.Raise gErrhandler.LastErrNo, "InitialData", gErrhandler.LastErrMsg
End Sub

Private Sub ChooseClick()
On Error GoTo ErrHandle
   
   If grdData.row <= 0 Then
      GoTo BEFORE_EXIT
   End If
   
   mSelected = True
   mRevenueTypeID = mCArray(grdData.row, GCOL.C_REVENUE_TYPE_ID)
   mRevenueTypeCode = mCArray(grdData.row, GCOL.C_REVENUE_TYPE_CODE)
   mRevenueTypeName = mCArray(grdData.row, GCOL.C_REVENUE_TYPE_NAME)
   
   Me.Hide
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChooseClick")
   Err.Raise gErrhandler.LastErrNo, "ChooseClick", gErrhandler.LastErrMsg
End Sub

Private Function ListRevenueType() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Integer
   Dim lngRowCount As Long
   Dim lngColCount As Long
   Dim strData() As String
   Dim cls As clsPipeData

   ListRevenueType = False
   
   strServiceName = "A3_LstRevenueType"
   
   mCArray.Clear
   mCGridEX.Rebind

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg, False) Then
      GoTo BEFORE_EXIT
   End If

   lngRowCount = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT"))
   lngColCount = val(SASDGetValue(gSaSc, lngSout, "COL_COUNT"))
   ReDim strData(GCOL.C_COUNT) As String
   Set cls = New clsPipeData
   
   With cls
      If Not .Init(gSaSc, ColumnPipe, lngRowCount, GCOL.C_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If
      
      Call .SetValue(GCOL.C_REVENUE_TYPE_ID, "REVENUE_TYPE_ID")
      Call .SetValue(GCOL.C_REVENUE_TYPE_CODE, "REVENUE_TYPE_CODE")
      Call .SetValue(GCOL.C_REVENUE_TYPE_NAME, "REVENUE_TYPE_NAME")
      
      For i = 1 To lngRowCount
         strData(GCOL.C_REVENUE_TYPE_ID) = .GetValue(GCOL.C_REVENUE_TYPE_ID)
         strData(GCOL.C_REVENUE_TYPE_CODE) = .GetValue(GCOL.C_REVENUE_TYPE_CODE)
         strData(GCOL.C_REVENUE_TYPE_NAME) = .GetValue(GCOL.C_REVENUE_TYPE_NAME)
         
         If Not mCArray.Add(strData) Then
            GoTo BEFORE_EXIT
         End If
      Next i
   End With
   
   mCGridEX.Rebind
   
   ListRevenueType = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ListRevenueType")
   Err.Raise gErrhandler.LastErrNo, "ListRevenueType", gErrhandler.LastErrMsg
End Function

