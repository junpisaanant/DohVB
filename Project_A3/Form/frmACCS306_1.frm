VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS306_1 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "รายละเอียดฎีกา [frmACCS306_1]"
   ClientHeight    =   7050
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   9060
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7050
   ScaleWidth      =   9060
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraCondition 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   795
      Left            =   53
      TabIndex        =   2
      Top             =   30
      Width           =   8955
      Begin EMS.SmartTextBox txtReqNo 
         Height          =   315
         Left            =   1590
         TabIndex        =   3
         Top             =   300
         Width           =   1500
         _ExtentX        =   2646
         _ExtentY        =   556
         NoChange        =   -1  'True
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
         FixLength       =   0
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.Label lblReqNo 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่ฎีกา"
         ForeColor       =   &H00FF0000&
         Height          =   330
         Left            =   675
         TabIndex        =   4
         Top             =   330
         Width           =   810
      End
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   90
      TabIndex        =   1
      Top             =   6630
      Width           =   1300
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   7700
      TabIndex        =   0
      Top             =   6630
      Width           =   1300
   End
   Begin GridEX20.GridEX grdData 
      Height          =   5700
      Left            =   60
      TabIndex        =   5
      Top             =   880
      Width           =   8940
      _ExtentX        =   15769
      _ExtentY        =   10054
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
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmACCS306_1.frx":0000
      FormatStyle(2)  =   "frmACCS306_1.frx":015C
      FormatStyle(3)  =   "frmACCS306_1.frx":020C
      FormatStyle(4)  =   "frmACCS306_1.frx":02C0
      FormatStyle(5)  =   "frmACCS306_1.frx":0398
      FormatStyle(6)  =   "frmACCS306_1.frx":0450
      ImageCount      =   0
      PrinterProperties=   "frmACCS306_1.frx":0530
   End
End
Attribute VB_Name = "frmACCS306_1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS306_1"
Private Const SCREEN_ID = "ACCS306_1"
Private Const TITLE_NAME = "รายละเอียดฎีกา"

Private Enum GCOL
   C_CHECK_BOX = 0
   C_REQ_NAME
   C_REQ_AMT
   C_DOC_NO
   C_REQ_PER_ID
   C_SUPPLIER_ID
   C_REQUEST
   C_ACCOUNT_NO
   C_REC_BOOK_BANK_ID
   C_PV_ESTIMATE_FLAG
   C_BANK_ID
   C_BOOK_BANK_NO_MAX_UNIT
   C_COUNT
End Enum

Private Enum GCOL_REF_REQ
   C_REQ_PER_ID
   C_REQ_NAME
   C_ACCOUNT_NO
   C_REQ_AMT
   C_REQUEST
   C_SUPPLIER_ID
   C_REC_BOOK_BANK_ID
   C_PV_ESTIMATE_FLAG
   C_BANK_ID
   C_BOOK_BANK_NO_MAX_UNIT
   C_COUNT
End Enum

Private mCArray As CgrdArray
Private mCGridEX As CGridEX

Private mSelected As Boolean
Private mReqID As String
Private mReqNo As String
Private mReqPerID As String
Private mReqName As String
Private mSupplierID As String
Private mAccountNo As String
Private mRecBookBankID As String
Private mTotalRequestAmount As String
Private mSelectedRequestAmount As String
Private mProcessCheckBox As Boolean
Private mRequestOrTax As String
Private mPvEstimateFlag As String
Private mSrhOption As String
Private mPVType As String
Private mBankID As String
Private mBookBankNoMaxUnit As String

Private mCArrayReqDoc As CgrdArray

'###############################################
'##                                              Property                                                    ##
'###############################################

Public Property Let P_REQ_ID(value As String)
   mReqID = value
End Property

Public Property Let P_REQ_NO(value As String)
   mReqNo = value
End Property

Public Property Let P_SRH_OPTION(value As String)
   mSrhOption = value
End Property

Public Property Let P_PV_TYPE(value As String)
   mPVType = value
End Property

Public Property Get P_SELECTED() As Boolean
   P_SELECTED = mSelected
End Property

Public Property Get P_REQ_PER_ID() As String
   P_REQ_PER_ID = mReqPerID
End Property

Public Property Get P_REQ_NAME() As String
   P_REQ_NAME = mReqName
End Property

Public Property Get P_TOTAL_REQ_AMT() As String
   P_TOTAL_REQ_AMT = mTotalRequestAmount
End Property

Public Property Get P_SELECTED_REQ_AMT() As String
   P_SELECTED_REQ_AMT = mSelectedRequestAmount
End Property

Public Property Get P_REQUEST_OR_TAX() As String
   P_REQUEST_OR_TAX = mRequestOrTax
End Property

Public Property Get P_SUPPLIER_ID() As String
   P_SUPPLIER_ID = mSupplierID
End Property

Public Property Get P_ACCOUNT_NO() As String
   P_ACCOUNT_NO = mAccountNo
End Property

Public Property Get P_REC_BOOK_BANK_ID() As String
   P_REC_BOOK_BANK_ID = mRecBookBankID
End Property

Public Property Get P_PV_ESTIMATE_FLAG() As String
   P_PV_ESTIMATE_FLAG = mPvEstimateFlag
End Property

Public Property Get P_BANK_ID() As String
   P_BANK_ID = mBankID
End Property

Public Property Get P_BOOK_BANK_NO_MAX_UNIT() As String
   P_BOOK_BANK_NO_MAX_UNIT = mBookBankNoMaxUnit
End Property

Public Property Get P_CARRAY_REQ_DOC() As CgrdArray
   Set P_CARRAY_REQ_DOC = mCArrayReqDoc
End Property

'###############################################
'##                                          Form Event                                                  ##
'###############################################

Private Sub Form_Load()
On Error GoTo ErrHandle
    
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   
   Call InitForm_Style(Me, blnSetGrid:=True)
   Call InitialGrid
   Call SetControlProperty
   Call SetTabIndex
   Call InitialData

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   Err.Raise gErrhandler.LastErrNo, "SetUI", gErrhandler.LastErrMsg
End Sub

'###############################################
'##                                Command Button Event                                    ##
'###############################################

Private Sub cmdChoose_Click()
On Error GoTo ErrHandle
   Dim i As Integer
   Dim strData(GCOL_REF_REQ.C_COUNT) As String
   Set mCArrayReqDoc = New CgrdArray
   Call mCArrayReqDoc.Init(GCOL_REF_REQ.C_COUNT)
   If mSrhOption = "B" Then
      Dim dblTotalRequestAmount As Double
      Dim dblSelectedRequestAmount As Double
      
      dblTotalRequestAmount = 0
      dblSelectedRequestAmount = 0
      For i = 1 To mCArray.ItemCount
         If mCArray(i, GCOL.C_CHECK_BOX) = "1" Or mCArray(i, GCOL.C_CHECK_BOX) = "-1" Then
            strData(GCOL_REF_REQ.C_REQ_PER_ID) = mCArray(i, GCOL.C_REQ_PER_ID)
            strData(GCOL_REF_REQ.C_REQ_NAME) = mCArray(i, GCOL.C_REQ_NAME)
            strData(GCOL_REF_REQ.C_ACCOUNT_NO) = mCArray(i, GCOL.C_ACCOUNT_NO)
            strData(GCOL_REF_REQ.C_REQ_AMT) = mCArray(i, GCOL.C_REQ_AMT)
            strData(GCOL_REF_REQ.C_REQUEST) = mCArray(i, GCOL.C_REQUEST)
            strData(GCOL_REF_REQ.C_SUPPLIER_ID) = mCArray(i, GCOL.C_SUPPLIER_ID)
            strData(GCOL_REF_REQ.C_REC_BOOK_BANK_ID) = mCArray(i, GCOL.C_REC_BOOK_BANK_ID)
            strData(GCOL_REF_REQ.C_PV_ESTIMATE_FLAG) = mCArray(i, GCOL.C_PV_ESTIMATE_FLAG)
            strData(GCOL_REF_REQ.C_BANK_ID) = mCArray(i, GCOL.C_BANK_ID)
            strData(GCOL_REF_REQ.C_BOOK_BANK_NO_MAX_UNIT) = mCArray(i, GCOL.C_BOOK_BANK_NO_MAX_UNIT)
            
            dblSelectedRequestAmount = dblSelectedRequestAmount + CDbl(mCArray(i, GCOL.C_REQ_AMT))
            If Not mCArrayReqDoc.Add(strData) Then GoTo BEFORE_EXIT
         End If

         dblTotalRequestAmount = dblTotalRequestAmount + CDbl(mCArray(i, GCOL.C_REQ_AMT))
      Next i

      mTotalRequestAmount = Format_Number(CStr(dblTotalRequestAmount))
      mSelectedRequestAmount = Format_Number(CStr(dblSelectedRequestAmount))
   Else
      mReqName = mCArray(grdData.Row, GCOL.C_REQ_NAME)
      mSupplierID = mCArray(grdData.Row, GCOL.C_SUPPLIER_ID)
      mAccountNo = mCArray(grdData.Row, GCOL.C_ACCOUNT_NO)
      mRecBookBankID = mCArray(grdData.Row, GCOL.C_REC_BOOK_BANK_ID)
      mRequestOrTax = mCArray(grdData.Row, GCOL.C_REQUEST)
      mPvEstimateFlag = mCArray(grdData.Row, GCOL.C_PV_ESTIMATE_FLAG)
      mBankID = mCArray(grdData.Row, GCOL.C_BANK_ID)
      mBookBankNoMaxUnit = mCArray(grdData.Row, GCOL.C_BOOK_BANK_NO_MAX_UNIT)

      Call CalculateRequestAmount
   End If

   mSelected = True

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdChoose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   
   mSelected = False
   
   Unload Me
   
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

Private Sub grdData_Click()
On Error GoTo ErrHandle
   
   If grdData.COL <> GCOL.C_CHECK_BOX + 1 Then
      GoTo BEFORE_EXIT
   End If

   mCArray(grdData.Row, GCOL.C_CHECK_BOX) = grdData.value(GCOL.C_CHECK_BOX + 1)
   
   If (mCArray(grdData.Row, GCOL.C_CHECK_BOX) = "1" Or mCArray(grdData.Row, GCOL.C_CHECK_BOX) = "-1") Then
      mProcessCheckBox = True
   Else
      mProcessCheckBox = False
   End If
   
   Call ProcessGridCheckbox
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_Click")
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

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "เลือก", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้ขอเบิก", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ขอเบิก", 2, jgexAlignRight)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "DOC_NO", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "REQ_PER_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "SUPPLIER_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ACCOUNT_NO", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "REC_BOOK_BANK_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PV_ESTIMATE_FLAG", 0, jgexAlignCenter, , , False)

   m_TotalWidth = 9
   
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.Init(GCOL.C_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
   grdData.AllowEdit = True
   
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
   
   Dim Index As Integer
   
   Index = 0
   txtReqNo.tabIndex = Index
   Index = Index + 1
   grdData.tabIndex = Index
   Index = Index + 1
   cmdChoose.tabIndex = Index
   Index = Index + 1
   cmdExit.tabIndex = Index
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub InitialData()
On Error GoTo ErrHandle
   
   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"
   
   txtReqNo.Enabled = False
   txtReqNo.TabStop = False
   cmdChoose.Enabled = False
   
   mSelected = False
   
   txtReqNo.Text = mReqNo
   
   If Not ListRequestDoc Then
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialData")
   Err.Raise gErrhandler.LastErrNo, "InitialData", gErrhandler.LastErrMsg
End Sub

Private Sub ProcessGridCheckbox()
On Error GoTo ErrHandle
   
   Dim i As Integer
   Dim iRow As Integer
   Dim blnCheclAtLeastOne As Boolean
   
   For i = 1 To mCArray.ItemCount
      If mCArray(i, GCOL.C_CHECK_BOX) = "1" Or mCArray(i, GCOL.C_CHECK_BOX) = "-1" Then
         blnCheclAtLeastOne = True
      End If
   Next i
   
   iRow = grdData.Row
   If Len(mCArray(iRow, GCOL.C_REQ_PER_ID)) <> 0 Then
      For i = 1 To mCArray.ItemCount
         If mCArray(iRow, GCOL.C_REQ_PER_ID) = mCArray(i, GCOL.C_REQ_PER_ID) And mCArray(iRow, GCOL.C_REQUEST) = mCArray(i, GCOL.C_REQUEST) Then
            If mProcessCheckBox Then
               mCArray(i, GCOL.C_CHECK_BOX) = "1"
            Else
               mCArray(i, GCOL.C_CHECK_BOX) = "0"
            End If
         Else
            If Not (mSrhOption = "B" And mPVType = "2") Then
               mCArray(i, GCOL.C_CHECK_BOX) = "0"
            End If
         End If
      Next i
      
      mCGridEX.Rebind
      grdData.Row = iRow
   End If
   
   cmdChoose.Enabled = blnCheclAtLeastOne
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ProcessGridCheckbox")
   Err.Raise gErrhandler.LastErrNo, "ProcessGridCheckbox", gErrhandler.LastErrMsg
End Sub

Private Sub CalculateRequestAmount()
On Error GoTo ErrHandle
   
   Dim i As Integer
   Dim dblTotalRequestAmount As Double
   Dim dblSelectedRequestAmount As Double
   
   dblTotalRequestAmount = 0
   dblSelectedRequestAmount = 0
   For i = 1 To mCArray.ItemCount
      If mCArray(i, GCOL.C_CHECK_BOX) = "1" Or mCArray(i, GCOL.C_CHECK_BOX) = "-1" Then
         mReqPerID = mCArray(i, GCOL.C_REQ_PER_ID)
         dblSelectedRequestAmount = dblSelectedRequestAmount + CDbl(mCArray(i, GCOL.C_REQ_AMT))
         mRequestOrTax = mCArray(i, GCOL.C_REQUEST)
      End If
      dblTotalRequestAmount = dblTotalRequestAmount + CDbl(mCArray(i, GCOL.C_REQ_AMT))
   Next i
   
   mTotalRequestAmount = Format_Number(CStr(dblTotalRequestAmount))
   mSelectedRequestAmount = Format_Number(CStr(dblSelectedRequestAmount))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalculateRequestAmount")
   Err.Raise gErrhandler.LastErrNo, "CalculateRequestAmount", gErrhandler.LastErrMsg
End Sub

Private Function ListRequestDoc() As Boolean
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

   ListRequestDoc = False
   
   strServiceName = "A3_LstRequestDoc"
   
   mCArray.Clear
   mCGridEX.Rebind

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSaSc, lngSin, "REQ_ID", mReqID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "SRH_OPTION", mSrhOption) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg, True) Then GoTo BEFORE_EXIT

   lngRowCount = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT"))
   lngColCount = val(SASDGetValue(gSaSc, lngSout, "COL_COUNT"))
   ReDim strData(GCOL.C_COUNT) As String
   Set cls = New clsPipeData
   
   With cls
      If Not .Init(gSaSc, columnpipe, lngRowCount, GCOL.C_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If
      
      Call .SetValue(GCOL.C_REQ_PER_ID, "REQ_PER_ID")
      Call .SetValue(GCOL.C_REQ_NAME, "REQ_NAME")
      Call .SetValue(GCOL.C_DOC_NO, "DOC_NO")
      Call .SetValue(GCOL.C_REQ_AMT, "REQ_AMT")
      Call .SetValue(GCOL.C_SUPPLIER_ID, "SUPPLIER_ID")
      Call .SetValue(GCOL.C_REQUEST, "REQUEST")
      Call .SetValue(GCOL.C_ACCOUNT_NO, "ACCOUNT_NO")
      Call .SetValue(GCOL.C_REC_BOOK_BANK_ID, "REC_BOOK_BANK_ID")
      Call .SetValue(GCOL.C_PV_ESTIMATE_FLAG, "PV_ESTIMATE_FLAG")
      Call .SetValue(GCOL.C_BANK_ID, "BANK_ID")
      Call .SetValue(GCOL.C_BOOK_BANK_NO_MAX_UNIT, "BOOK_BANK_NO_MAX_UNIT")

      For i = 1 To lngRowCount
         strData(GCOL.C_REQ_PER_ID) = .GetValue(GCOL.C_REQ_PER_ID)
         strData(GCOL.C_REQ_NAME) = .GetValue(GCOL.C_REQ_NAME)
         strData(GCOL.C_DOC_NO) = .GetValue(GCOL.C_DOC_NO)
         strData(GCOL.C_REQ_AMT) = Format_Number(.GetValue(GCOL.C_REQ_AMT))
         strData(GCOL.C_SUPPLIER_ID) = .GetValue(GCOL.C_SUPPLIER_ID)
         strData(GCOL.C_REQUEST) = .GetValue(GCOL.C_REQUEST)
         strData(GCOL.C_ACCOUNT_NO) = .GetValue(GCOL.C_ACCOUNT_NO)
         strData(GCOL.C_REC_BOOK_BANK_ID) = .GetValue(GCOL.C_REC_BOOK_BANK_ID)
         strData(GCOL.C_PV_ESTIMATE_FLAG) = .GetValue(GCOL.C_PV_ESTIMATE_FLAG)
         strData(GCOL.C_BANK_ID) = .GetValue(GCOL.C_BANK_ID)
         strData(GCOL.C_BOOK_BANK_NO_MAX_UNIT) = .GetValue(GCOL.C_BOOK_BANK_NO_MAX_UNIT)

         If Not mCArray.Add(strData) Then
            GoTo BEFORE_EXIT
         End If
      Next i

   End With
   
   mCGridEX.Rebind
   
   ListRequestDoc = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ListRequestDoc")
   Err.Raise gErrhandler.LastErrNo, "ListRequestDoc", gErrhandler.LastErrMsg
End Function
