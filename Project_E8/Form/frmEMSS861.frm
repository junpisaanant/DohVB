VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS861 
   BackColor       =   &H00FFFFFF&
   Caption         =   "เลือกพัสดุ"
   ClientHeight    =   4140
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   10425
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   4140
   ScaleWidth      =   10425
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdOk 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   90
      TabIndex        =   2
      Top             =   3660
      Width           =   1230
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   9090
      TabIndex        =   1
      Top             =   3660
      Width           =   1230
   End
   Begin VB.CheckBox ChkSelect 
      Height          =   225
      Left            =   150
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   120
      Width           =   225
   End
   Begin GridEX20.GridEX grdEX 
      Height          =   3180
      Left            =   90
      TabIndex        =   3
      Top             =   390
      Width           =   10215
      _ExtentX        =   18018
      _ExtentY        =   5609
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      AllowColumnDrag =   0   'False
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
      FormatStyle(1)  =   "frmEMSS861.frx":0000
      FormatStyle(2)  =   "frmEMSS861.frx":015C
      FormatStyle(3)  =   "frmEMSS861.frx":020C
      FormatStyle(4)  =   "frmEMSS861.frx":02C0
      FormatStyle(5)  =   "frmEMSS861.frx":0398
      FormatStyle(6)  =   "frmEMSS861.frx":0450
      ImageCount      =   0
      PrinterProperties=   "frmEMSS861.frx":0530
   End
   Begin VB.Label lblSelect 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      Caption         =   "เลือกทั้งหมด "
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   400
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Index           =   1
      Left            =   450
      MouseIcon       =   "frmEMSS861.frx":0708
      MousePointer    =   99  'Custom
      TabIndex        =   4
      Top             =   120
      Width           =   900
   End
End
Attribute VB_Name = "frmEMSS861"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS861"
Private Const SCREEN_ID = "EMSS861"
Private Const TITLE_NAME = "เลือกอะไหล่"
Private Const CONST_COL_COUNT = 21
Private Const CONST_CHKBOX = 0
Private Const CONST_NO = 1
Private Const CONST_DOC_NO = 2   ' เลขที่ จ.น. 5
Private Const CONST_MAKE_CODE = 3 '   ยี่ห้อ
Private Const CONST_MAKE_NAME = 4 '   ชื่อยี่ห้อ
Private Const CONST_PART_CODE = 5 '   หมายเลขพัสดุ
Private Const CONST_PART_NAME = 6 '   ชื่อพัสดุ
Private Const CONST_QUANTITY = 7 ' จำนวน
Private Const CONST_PRICE_MIN = 8 '   ประเมินราคาขั้นต่ำ
Private Const CONST_CURRENT_PRICE = 9 '  ราคาปัจจุบัน
Private Const CONST_LAST_SALES_PRICE = 10 '  ราคาขายทอดตลาดครั้งหลังสุด
Private Const CONST_PRICE_SALES = 11 ' ราคาขาย
Private Const CONST_PART_DISPOSAL_D_ID = 12 '   Id ของ DISPOSAL_D
Private Const CONST_PART_DISPOSAL_ID = 13 '  Id ของ DISPOSAL
Private Const CONST_JN5_D_ID = 14 '  ID JN5_D_ID
Private Const CONST_MAKE_ID = 15 '  ID ยี่ห้อ
Private Const CONST_STATUS = 16
Private Const CONST_CANCEL_ANN_REASON = 17 '   สาเหตุที่ยกเลิกประกาศขายทอดตลาด
Private Const CONST_CANCEL_ANN_FLAG = 18 ' สถานะยกเลิกประกาศขายทอดตลาดรายคัน Y:  ยกเลิกประกาศ N:  ใช้งาน
Private Const CONST_FIX = 19
Private Const CONST_DENY = 20

Private Const CONST_Y = "Y"
Private Const CONST_N = "N"
Private Const CONST_O = "O"
Private Const CONST_W = "W"
Private Const CONST_C = "C"
Private Const CONST_Y_DETAIL = "ยกเลิกประกาศ"
Private Const CONST_N_DETAIL = "ไม่ยกเลิก"
Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private mDialogResult As VbMsgBoxResult

Private Sub ChkSelect_Click()
   On Error Resume Next
   If ChkSelect.tag = "*" Then Exit Sub
   If ChkSelect.value Then
      Call ListCheckBox(-1)
   Else
      Call ListCheckBox(0)
   End If
   Call CheckGrid
End Sub

Private Sub cmdOK_Click()
On Error GoTo ErrHandle
   mDialogResult = vbOK
   Unload Me
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdExit_Click", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Initialize()
   Set mLock = New clsLockUI
   mDialogResult = vbCancel
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Set frmEMSS861 = Nothing
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Call InitForm_Style(Me, True, True, True)
   Call SET_UI
   Call InitialGrid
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

Private Sub InitialGrid()
   On Error GoTo ErrHandle
   Dim colNew As JSColumn
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   Call Grid_Init_Default(grdEX, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "เลือก", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่จน.5", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยี่ห้อ", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อยีห้อ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "พัสดุ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อพัสดุ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน", 1, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาประเมินขั้นต่ำ", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาที่เหลือในปัจจุบัน", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาขายทอดตลาดครั้งสุดท้าย", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาขายทอดตลาด", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "CONST_PART_DISPOSAL_D_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "CONST_PART_DISPOSAL_ID", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "JN5_D_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "MAKE_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เหตุผลที่ยกเลิก", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "CANCEL_ANN_FLAG", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "FIX_PRICE_FLAG", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "DENY_FLAG", 0, jgexAlignCenter, , , False)
   m_TotalWidth = 18
'   Call CrateGrid(grdEX, m_GXColumns, m_TotalWidth)
'   Set mCGridEx = New CGridEX
'   Set mCArray = New CgrdArray
'   Call mCArray.Init(CONST_COL_COUNT)
'   Call mCGridEx.InitObject(grdEX, mCArray, , False)
'   grdEX.AllowDelete = True
'   mCGridEx.AutoSortColumn = False
'   mCGridEx.NotColumnResize = True
Call CrateGrid(grdEX, m_GXColumns, m_TotalWidth)
Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray
Call mCArray.init(CONST_COL_COUNT)
Call mCGridEx.InitObject(grdEX, mCArray, , False)
Call mCGridEx.Prompt_Add(CONST_CHKBOX + 1)
grdEX.AllowEdit = True
mCGridEx.AutoSortColumn = False
mCGridEx.NotColumnResize = True
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Public Function LoadData(ByVal sServiceType As String, ByVal sCode As String) As Boolean
On Error GoTo ErrHandle
Dim pInSASD As Long
Dim pOutSASD As Long
Dim mServiceName As String
Dim s As String
Dim r As Long
Dim i As Long
Dim k As Long
Dim n As Long

   pInSASD = gSaSc.SASDAlloc
   If Not modUtil.SASDClear(gSaSc, pInSASD) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pInSASD, "OPTION", "D") Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pInSASD, "SERVICE_OPTION", sServiceType) Then GoTo BEFORE_EXIT
   If sServiceType = "S" Then
      If Not SASDAddVar(gSaSc, pInSASD, "PART_DISPOSAL_ID", sCode) Then GoTo BEFORE_EXIT
   Else
      If Not modUtil.SASDAddVar(gSaSc, pInSASD, "DOC_NO", sCode) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar(gSaSc, pInSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar(gSaSc, pInSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar(gSaSc, pInSASD, "DISPOSAL_METHOD_ID", gConstDISPOSAL_METHOD_ID_1) Then GoTo BEFORE_EXIT
   End If

   mServiceName = "E8_GetPartBefDisposal"
   If Not modUtil.CallService(gSaSc, mServiceName, pInSASD, pOutSASD, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If pOutSASD <= 0 Then
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
      Call EndProgram
      GoTo BEFORE_EXIT
   End If
   
   s = gSaSc.SASDGetValue(pOutSASD, RET_CODE)
   r = val(s)
   If r = RET_DATA_NOT_FOUND Then
      Call GetResMsg(0, GetMsg(No_Data_Found, "เลขที่ประกาศ"), , vbInformation, MSG_TITLE_INFORMATION)
      GoTo BEFORE_EXIT
   End If
   If r >= RET_INVALID_NOT_NULL Then
      s = gSaSc.SASDGetValue(pOutSASD, RET_MSG)
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , s, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
   
   mCArray.Clear
   ReDim pData(0 To CONST_COL_COUNT - 1) As String
   n = val(gSaSc.SASDGetValue(pOutSASD, "ROW_COUNT"))
   If n = 0 Then
      Call GetResMsg(0, "ไม่พบรายการวัสดุเครื่องจักรกล", , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   k = 0
   For i = 0 To n - 1
      s = SASDGetValue_Array(gSaSc, pOutSASD, "P126_ID", i)
      If Len(s) = 0 Then
         k = k + 1
         pData(CONST_NO) = k
         pData(CONST_PART_DISPOSAL_D_ID) = SASDGetValue_Array(gSaSc, pOutSASD, "PART_DISPOSAL_D_ID", i)
         pData(CONST_PART_DISPOSAL_ID) = SASDGetValue_Array(gSaSc, pOutSASD, "PART_DISPOSAL_ID", i)
         pData(CONST_JN5_D_ID) = SASDGetValue_Array(gSaSc, pOutSASD, "JN5_D_ID", i)
         pData(CONST_DOC_NO) = SASDGetValue_Array(gSaSc, pOutSASD, "DOC_NO", i)
         pData(CONST_MAKE_ID) = SASDGetValue_Array(gSaSc, pOutSASD, "MAKE_ID", i)
         pData(CONST_MAKE_CODE) = SASDGetValue_Array(gSaSc, pOutSASD, "MAKE_CODE", i)
         pData(CONST_MAKE_NAME) = SASDGetValue_Array(gSaSc, pOutSASD, "MAKE_NAME", i)
         pData(CONST_PART_CODE) = SASDGetValue_Array(gSaSc, pOutSASD, "PART_CODE", i)
         pData(CONST_PART_NAME) = SASDGetValue_Array(gSaSc, pOutSASD, "PART_NAME", i)
         pData(CONST_QUANTITY) = Format_Number(SASDGetValue_Array(gSaSc, pOutSASD, "QUANTITY", i), 0, True)
         pData(CONST_CURRENT_PRICE) = Format_Number(SASDGetValue_Array(gSaSc, pOutSASD, "CURRENT_PRICE", i), 2, True)
         pData(CONST_LAST_SALES_PRICE) = Format_Number(SASDGetValue_Array(gSaSc, pOutSASD, "LAST_SALES_PRICE", i), 2, True)
         pData(CONST_PRICE_MIN) = Format_Number(SASDGetValue_Array(gSaSc, pOutSASD, "PRICE_MIN", i), 2, True)
         pData(CONST_PRICE_SALES) = Format_Number(SASDGetValue_Array(gSaSc, pOutSASD, "PRICE_SALES", i), 2, True)
         pData(CONST_CANCEL_ANN_REASON) = SASDGetValue_Array(gSaSc, pOutSASD, "CANCEL_ANN_REASON", i)
         pData(CONST_CANCEL_ANN_FLAG) = SASDGetValue_Array(gSaSc, pOutSASD, "CANCEL_ANN_FLAG", i)
         
         If SASDGetValue_Array(gSaSc, pOutSASD, "FIX_PRICE_FLAG", i) = "" Then
            pData(CONST_FIX) = CONST_N
         Else
            pData(CONST_FIX) = Trim(SASDGetValue_Array(gSaSc, pOutSASD, "FIX_PRICE_FLAG", i))
         End If

         If SASDGetValue_Array(gSaSc, pOutSASD, "DENY_FLAG", i) = "" Then
            pData(CONST_DENY) = CONST_N
         Else
            pData(CONST_DENY) = Trim(SASDGetValue_Array(gSaSc, pOutSASD, "DENY_FLAG", i))
         End If
         
         mCArray.Add pData
      End If
   Next
   mCGridEx.Rebind
   
   LoadData = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pInSASD, pOutSASD)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pInSASD, pOutSASD)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Public Property Get DialogResult() As VbMsgBoxResult
   DialogResult = mDialogResult
End Property

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   mDialogResult = vbCancel
   Unload Me
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdExit_Click", gErrhandler.LastErrMsg
End Sub

Private Sub SET_UI()
On Error GoTo ErrHandle

   cmdOk.enabled = False
   Call CenterForm(Me)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SET_UI")
   Err.Raise gErrhandler.LastErrNo, "SET_UI", gErrhandler.LastErrMsg
End Sub

Private Sub ListCheckBox(ByVal mCase As Integer)
On Error Resume Next
Dim i As Long
  For i = 1 To mCArray.ItemCount
     mCArray.data(i, CONST_CHKBOX) = mCase
  Next
  mCGridEx.Rebind
End Sub

Private Sub grdEX_Change()
   On Error Resume Next
   Call CheckGrid
End Sub

Private Sub CheckGrid()
On Error Resume Next
Dim i As Long
Dim nSelected As Long
   
   For i = 1 To grdEX.ItemCount
     If i = grdEX.RowIndex(grdEX.Row) Then
          If val(grdEX.value(CONST_CHKBOX + 1)) <> 0 Then
             nSelected = nSelected + 1
          End If
     Else
         If val(mCArray.data(i, CONST_CHKBOX)) <> 0 Then
            nSelected = nSelected + 1
         End If
     End If
   Next
   If nSelected > 0 Then
      cmdOk.enabled = True
   Else
      cmdOk.enabled = False
   End If
   
   ChkSelect.tag = "*"
   If nSelected = grdEX.ItemCount Then
      If ChkSelect.value = vbUnchecked Then
         ChkSelect.value = vbChecked
      End If
   Else
      If ChkSelect.value = vbChecked Then
         ChkSelect.value = vbUnchecked
      End If
   End If
   ChkSelect.tag = ""
End Sub

Public Property Get ItemCount() As Long
   ItemCount = mCArray.ItemCount
End Property

Public Property Get IsChecked(ByVal Index As Long) As Boolean
   IsChecked = val(mCArray.data(Index + 1, CONST_CHKBOX)) <> 0
End Property

Public Property Get DOC_NO(ByVal Index As Long) As String
   DOC_NO = mCArray.data(Index + 1, CONST_DOC_NO)
End Property

Public Property Get MAKE_CODE(ByVal Index As Long) As String
   MAKE_CODE = mCArray.data(Index + 1, CONST_MAKE_CODE)
End Property

Public Property Get MAKE_NAME(ByVal Index As Long) As String
   MAKE_NAME = mCArray.data(Index + 1, CONST_MAKE_NAME)
End Property

Public Property Get PART_CODE(ByVal Index As Long) As String
   PART_CODE = mCArray.data(Index + 1, CONST_PART_CODE)
End Property

Public Property Get PART_NAME(ByVal Index As Long) As String
   PART_NAME = mCArray.data(Index + 1, CONST_PART_NAME)
End Property

Public Property Get QUANTITY(ByVal Index As Long) As String
   QUANTITY = mCArray.data(Index + 1, CONST_QUANTITY)
End Property

Public Property Get PRICE_MIN(ByVal Index As Long) As String
   PRICE_MIN = mCArray.data(Index + 1, CONST_PRICE_MIN)
End Property

Public Property Get CURRENT_PRICE(ByVal Index As Long) As String
   CURRENT_PRICE = mCArray.data(Index + 1, CONST_CURRENT_PRICE)
End Property

Public Property Get LAST_SALES_PRICE(ByVal Index As Long) As String
   LAST_SALES_PRICE = mCArray.data(Index + 1, CONST_LAST_SALES_PRICE)
End Property

Public Property Get PRICE_SALES(ByVal Index As Long) As String
   PRICE_SALES = mCArray.data(Index + 1, CONST_PRICE_SALES)
End Property

Public Property Get PART_DISPOSAL_D_ID(ByVal Index As Long) As String
   PART_DISPOSAL_D_ID = mCArray.data(Index + 1, CONST_PART_DISPOSAL_D_ID)
End Property

Public Property Get PART_DISPOSAL_ID(ByVal Index As Long) As String
   PART_DISPOSAL_ID = mCArray.data(Index + 1, CONST_PART_DISPOSAL_ID)
End Property

Public Property Get JN5_D_ID(ByVal Index As Long) As String
   JN5_D_ID = mCArray.data(Index + 1, CONST_JN5_D_ID)
End Property

Public Property Get MAKE_ID(ByVal Index As Long) As String
   MAKE_ID = mCArray.data(Index + 1, CONST_MAKE_ID)
End Property

Public Property Get STATUS(ByVal Index As Long) As String
   STATUS = mCArray.data(Index + 1, CONST_STATUS)
End Property

Public Property Get CANCEL_ANN_REASON(ByVal Index As Long) As String
   CANCEL_ANN_REASON = mCArray.data(Index + 1, CONST_CANCEL_ANN_REASON)
End Property

Public Property Get CANCEL_ANN_FLAG(ByVal Index As Long) As String
   CANCEL_ANN_FLAG = mCArray.data(Index + 1, CONST_CANCEL_ANN_FLAG)
End Property

Public Property Get FIX_PRICE_FLAG(ByVal Index As Long) As String
   FIX_PRICE_FLAG = mCArray.data(Index + 1, CONST_FIX)
End Property

Public Property Get DENY_FLAG(ByVal Index As Long) As String
   DENY_FLAG = mCArray.data(Index + 1, CONST_DENY)
End Property
