VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSSA51 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "รายการวัสดุสำนักงานที่ไม่พอจ่าย"
   ClientHeight    =   5265
   ClientLeft      =   2985
   ClientTop       =   2220
   ClientWidth     =   10815
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5265
   ScaleWidth      =   10815
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdApprPay 
      Caption         =   "ยืนยันจ่ายตามยอดคงเหลือ"
      Height          =   375
      Left            =   60
      TabIndex        =   0
      Top             =   4815
      Width           =   2100
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   9440
      TabIndex        =   1
      Top             =   4815
      Width           =   1300
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4665
      Left            =   60
      TabIndex        =   2
      Top             =   90
      Width           =   10680
      _ExtentX        =   18838
      _ExtentY        =   8229
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      AllowEdit       =   0   'False
      BorderStyle     =   3
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmEMSSA51.frx":0000
      FormatStyle(2)  =   "frmEMSSA51.frx":015C
      FormatStyle(3)  =   "frmEMSSA51.frx":020C
      FormatStyle(4)  =   "frmEMSSA51.frx":02C0
      FormatStyle(5)  =   "frmEMSSA51.frx":0398
      FormatStyle(6)  =   "frmEMSSA51.frx":0450
      FormatStyle(7)  =   "frmEMSSA51.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmEMSSA51.frx":0550
   End
End
Attribute VB_Name = "frmEMSSA51"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSSA51"
Private Const SCREEN_ID = "EMSSA51"
Private Const TITLE_NAME = "รายการพัสดุที่ไม่พอจ่าย"

Private Enum GCOL
   C_SEQUENCE
   C_OFFICE_MAT_TYPE_NAME
   C_OFFICE_MAT_CODE
   C_OFFICE_MAT_NAME
   C_QUANTITY
   C_REMAIN_PAY
   C_REMAIN_QUANTITY
   C_OFFICE_MAT_TYPE_CODE
   C_COUNT
End Enum

Private Const SVO_APPROVE_N As String = "N" ' ยืนยันการจ่าย
Private Const SVO_APPROVE_E As String = "E" ' ยืนยันการจ่าย (ระบุจำนวน)

Private Const OPT_CHECK_REMAIN_YES As String = "Y" ' ตรวจสอบ
Private Const OPT_CHECK_REMAIN_NO As String = "N" ' ไม่ตรวจสอบ

Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Private mSelected As Boolean
Private mSout As Long
Private mF102ID As String
Private mPayDate As String
Private mPayName As String
Private mPayApprName As String
Private mPayApprDate As String
Private mAccountName As String
Private mAccountDate As String
Private mReceiveName As String
Private mReceivePos As String
Private mReceiveDetail As String
Private mReceiveDate As String
Private mShowDataOnly As Boolean


'###############################################
'##                                              Property                                                    ##
'###############################################

Public Property Get P_SELECTED() As Boolean
   P_SELECTED = mSelected
End Property

Public Property Let P_SOUT(value As Long)
   mSout = value
End Property

Public Property Let P_F102_ID(value As String)
   mF102ID = value
End Property

Public Property Let P_PAY_DATE(value As String)
   mPayDate = value
End Property

Public Property Let P_PAY_NAME(value As String)
   mPayName = value
End Property

Public Property Let P_PAY_APPR_NAME(value As String)
   mPayApprName = value
End Property

Public Property Let P_PAY_APPR_DATE(value As String)
   mPayApprDate = value
End Property

Public Property Let P_ACCOUNT_NAME(value As String)
   mAccountName = value
End Property

Public Property Let P_ACCOUNT_DATE(value As String)
   mAccountDate = value
End Property

Public Property Let P_RECEIVE_NAME(value As String)
   mReceiveName = value
End Property

Public Property Let P_RECEIVE_POS(value As String)
   mReceivePos = value
End Property

Public Property Let P_RECEIVE_DETAIL(value As String)
   mReceiveDetail = value
End Property

Public Property Let P_RECEIVE_DATE(value As String)
   mReceiveDate = value
End Property

Public Property Let P_SHOW_DATA_ONLY(value As Boolean)
   mShowDataOnly = value
End Property

'###############################################
'##                                          Form Event                                                  ##
'###############################################

Private Sub Form_Load()
On Error GoTo ErrHandle
   
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Call InitForm_Style(Me, True, True, frmSearch:=False)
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
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Set mLock = Nothing
   Set mCArray = Nothing
   Set mCGridEx = Nothing
   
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

Private Sub cmdApprPay_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If Not ApprovePay Then
      GoTo BEFORE_EXIT
   End If
   
   mSelected = True
   
   Me.Hide
   
BEFORE_EXIT:
   If Not mLock Is Nothing And Not mSelected Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdApprPay_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   
   mSelected = False
   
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

'###############################################
'##                                         Sub & Function                                            ##
'###############################################

Private Sub InitialGrid()
On Error GoTo ErrHandle
   
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, True, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 7, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อประเภทพัสดุ", 12, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขพัสดุ", 16, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อพัสดุ", 16, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนที่ขอเบิก", 17, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนค้างจ่าย", 17, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยอดคงเหลือที่จ่ายได้", 17, jgexAlignRight)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "OFFICE_MAT_TYPE_CODE", 0, jgexAlignCenter, , , False)
   
   m_TotalWidth = 100

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(GCOL.C_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialGrid")
   Err.Raise gErrhandler.LastErrNo, "InitialGrid", gErrhandler.LastErrMsg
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

Private Sub SetTabIndex()
On Error GoTo ErrHandle
   
   Dim index As Integer
   
   index = 0
   grdData.tabIndex = index
   index = index + 1
   cmdApprPay.tabIndex = index
   index = index + 1
   cmdExit.tabIndex = index
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub InitialData()
On Error GoTo ErrHandle
   
   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"
   Screen.MousePointer = vbDefault
   
   mSelected = False
   
   If mShowDataOnly Then
      cmdApprPay.Visible = False
   End If
   
   If Not ListStockNotEnough Then
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialData")
   Err.Raise gErrhandler.LastErrNo, "InitialData", gErrhandler.LastErrMsg
End Sub

Private Function ListStockNotEnough() As Boolean
On Error GoTo ErrHandle
   
   Dim i As Integer
   Dim lngRowCount As Long
   Dim lngColCount As Long
   Dim strData() As String
   Dim cls As clsPipeData
   
   ListStockNotEnough = False
   
   lngRowCount = val(SASDGetValue(gSaSc, mSout, "ROW_COUNT"))
   lngColCount = val(SASDGetValue(gSaSc, mSout, "COL_COUNT"))
   
   ReDim strData(GCOL.C_COUNT) As String
   Set cls = New clsPipeData
   
   With cls
      If Not .init(gSaSc, ColumnPipe, lngRowCount, GCOL.C_COUNT, mSout) Then
         GoTo BEFORE_EXIT
      End If
            
      Call .SetValue(GCOL.C_OFFICE_MAT_TYPE_CODE, "OFFICE_MAT_TYPE_CODE")
      Call .SetValue(GCOL.C_OFFICE_MAT_TYPE_NAME, "OFFICE_MAT_TYPE_NAME")
      Call .SetValue(GCOL.C_OFFICE_MAT_CODE, "OFFICE_MAT_CODE")
      Call .SetValue(GCOL.C_OFFICE_MAT_NAME, "OFFICE_MAT_NAME")
      Call .SetValue(GCOL.C_QUANTITY, "QUANTITY")
      Call .SetValue(GCOL.C_REMAIN_PAY, "REMAIN_PAY")
      Call .SetValue(GCOL.C_REMAIN_QUANTITY, "REMAIN_QUANTITY")
      
      For i = 1 To lngRowCount
         strData(GCOL.C_SEQUENCE) = i
         strData(GCOL.C_OFFICE_MAT_TYPE_CODE) = .GetValue(GCOL.C_OFFICE_MAT_TYPE_CODE)
         strData(GCOL.C_OFFICE_MAT_TYPE_NAME) = .GetValue(GCOL.C_OFFICE_MAT_TYPE_NAME)
         strData(GCOL.C_OFFICE_MAT_CODE) = .GetValue(GCOL.C_OFFICE_MAT_CODE)
         strData(GCOL.C_OFFICE_MAT_NAME) = .GetValue(GCOL.C_OFFICE_MAT_NAME)
         strData(GCOL.C_QUANTITY) = Format_Number(.GetValue(GCOL.C_QUANTITY), 0)
         strData(GCOL.C_REMAIN_PAY) = Format_Number(.GetValue(GCOL.C_REMAIN_PAY), 0)
         strData(GCOL.C_REMAIN_QUANTITY) = Format_Number(.GetValue(GCOL.C_REMAIN_QUANTITY), 0)
         
         If Not mCArray.Add(strData) Then
            GoTo BEFORE_EXIT
         End If
      Next i
   End With
   
   mCGridEx.Rebind
   
   ListStockNotEnough = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ListStockNotEnough")
   Err.Raise gErrhandler.LastErrNo, "ListStockNotEnough", gErrhandler.LastErrMsg
End Function

Private Function ApprovePay() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim strServiceOption As String
   Dim strF102ID As String
   Dim strOrgID As String
   Dim strPayDate As String
   Dim strPayName As String
   Dim strPayApprName As String
   Dim strPayApprDate As String
   Dim strAccountName As String
   Dim strAccountDate As String
   Dim strReceiveName As String
   Dim strReceivePos As String
   Dim strReceiveDetail As String
   Dim strReceiveDate As String
   Dim strCheckRemain As String
   
   ApprovePay = False
   
   strServiceName = "E10_ApprovePay"

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strServiceOption = SVO_APPROVE_N
   strF102ID = mF102ID
   strOrgID = gUser.ORG_ID
   strPayDate = mPayDate
   strPayName = mPayName
   strPayApprName = mPayApprName
   strPayApprDate = mPayApprDate
   strAccountName = mAccountName
   strAccountDate = mAccountDate
   strReceiveName = mReceiveName
   strReceivePos = mReceivePos
   strReceiveDetail = mReceiveDetail
   strReceiveDate = mReceiveDate
   strCheckRemain = OPT_CHECK_REMAIN_NO
   
   If Not SASDAddVar(gSaSc, lngSin, "SERVICE_OPTION", strServiceOption) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "F102_ID", strF102ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", strOrgID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "PAY_DATE", strPayDate) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "PAY_NAME", strPayName) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "PAY_APPR_NAME", strPayApprName) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "PAY_APPR_DATE", strPayApprDate) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "ACCOUNT_NAME", strAccountName) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "ACCOUNT_DATE", strAccountDate) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "RECEIVE_NAME", strReceiveName) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "RECEIVE_POS", strReceivePos) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "RECEIVE_DETAIL", strReceiveDetail) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "RECEIVE_DATE", strReceiveDate) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "CHECK_REMAIN", strCheckRemain) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Update(gSaSc, lngSout, lngRetCode, strRetMsg) Then
      GoTo BEFORE_EXIT
   End If
   
   ApprovePay = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ApprovePay")
   Err.Raise gErrhandler.LastErrNo, "ApprovePay", gErrhandler.LastErrMsg
End Function
