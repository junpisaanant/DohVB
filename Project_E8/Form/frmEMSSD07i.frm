VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSSD07i 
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
      TabIndex        =   3
      Top             =   3660
      Width           =   1230
   End
   Begin VB.CheckBox chkSelectAll 
      Height          =   225
      Left            =   150
      TabIndex        =   0
      Top             =   90
      Width           =   225
   End
   Begin GridEX20.GridEX grdData 
      Height          =   3180
      Left            =   90
      TabIndex        =   1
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
      FormatStyle(1)  =   "frmEMSSD07i.frx":0000
      FormatStyle(2)  =   "frmEMSSD07i.frx":015C
      FormatStyle(3)  =   "frmEMSSD07i.frx":020C
      FormatStyle(4)  =   "frmEMSSD07i.frx":02C0
      FormatStyle(5)  =   "frmEMSSD07i.frx":0398
      FormatStyle(6)  =   "frmEMSSD07i.frx":0450
      ImageCount      =   0
      PrinterProperties=   "frmEMSSD07i.frx":0530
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
      MouseIcon       =   "frmEMSSD07i.frx":0708
      MousePointer    =   99  'Custom
      TabIndex        =   4
      Top             =   105
      Width           =   900
   End
End
Attribute VB_Name = "frmEMSSD07i"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSSD07i"
Private Const SCREEN_ID = "EMSSD07i"
Private Const TITLE_NAME = "เลือกครุภัณฑ์"

Private Const CONST_O = "O"
Private Const CONST_W = "W"
Private Const CONST_C = "C"

Private Const CONST_Y_DETAIL = "ยกเลิก"
Private Const CONST_N_DETAIL = "ใช้งาน"

Private mCGridEx As CGridEX
Private mCArray As CgrdArray

Private mDialogResult As VbMsgBoxResult
Private m_strOffDisposalID As String

Public Property Let in_OffDisposalID(ByVal strValue As String)
   m_strOffDisposalID = strValue
End Property

Public Property Get DialogResult() As VbMsgBoxResult
   DialogResult = mDialogResult
End Property

Public Function Get_Result(ByRef outMCArray As CgrdArray) As Boolean
On Error GoTo ErrHandle

   If Not modUtil.CloneCGridArray_EX(mCArray, outMCArray, , OPT_EQUAL, D07i_GCOL.C_CHECK_BOX, CHECK_TRUE) Then
      GoTo BEFORE_EXIT
   End If
   
   Get_Result = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Get_Result")
   Err.Raise gErrhandler.LastErrNo, "Get_Result", gErrhandler.LastErrMsg
End Function

Public Function LoadData() As Boolean
   On Error GoTo ErrHandle
   Dim lngSin As Long
   Dim lngSout As Long
   Dim mServiceName As String

   Dim i As Long, lngRowCount As Long
   Dim pData() As String
   Dim cls As clsPipeData
   
   mCArray.Clear
   
   mServiceName = "E13_GetOffDisposal"
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "SERVICE_OPTION", gConst_EXACTLY_METHOD_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "PROCESS_OPTION", "D") Then GoTo BEFORE_EXIT 'Option D บันทึกผลการขายทอดตลาด
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "OFF_DISPOSAL_ID", m_strOffDisposalID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "DISPOSAL_METHOD_ID", gConstDISPOSAL_METHOD_ID_1) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "DOC_STATUS", "O") Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, mServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION, Load_Data_Fail) Then GoTo BEFORE_EXIT
   ' ทำไว้เพราะ Service ส่งข้อความ PUT_THAI_MSG เป็นข้อความเต็ม
   ' ทำให้ข้อความไม่สามารถมา CONCAT กับข้อความในฟังก์ชัน SASDShow_Return_Get ได้
   ' เลยเอาไว้แสดงข้อความ "ไม่พบข้อมูล" อย่างเดียว
   If SASDGetValue(gSaSc, lngSout, "RET_CODE") = RET_DATA_NOT_FOUND Then
      If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   Else
      If Not SASDShow_Return_None(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   End If
   
   lngRowCount = val(SASDGetValue(gSaSc, lngSout, ROW_COUNT))
   If lngRowCount = 0 Then GoTo BEFORE_EXIT
   
   ReDim pData(D07i_GCOL.C_COUNT) As String
   Set cls = New clsPipeData
   With cls
      
      If Not .init(gSaSc, ColumnPipe, lngRowCount, D07i_GCOL.C_COUNT, lngSout) Then GoTo BEFORE_EXIT
      
      Call .SetValue(D07i_GCOL.C_OFF_DISPOSAL_D_ID, "OFF_DISPOSAL_D_ID")
      
      Call .SetValue(D07i_GCOL.C_JN5_ID, "JN5_ID")
      Call .SetValue(D07i_GCOL.C_JN5_ORG_ID, "JN5_ORG_ID")
      Call .SetValue(D07i_GCOL.C_JN5_ORG_CODE, "JN5_ORG_CODE")
      Call .SetValue(D07i_GCOL.C_JN5_ORG_SUBCODE, "JN5_ORG_SUBCODE")
      Call .SetValue(D07i_GCOL.C_JN5_ORG_NAME, "JN5_ORG_NAME")
      Call .SetValue(D07i_GCOL.C_JN5_BUDGET_TYPE, "JN5_BUDGET_TYPE")
      Call .SetValue(D07i_GCOL.C_JN5_DOC_NO, "JN5_DOC_NO")
      Call .SetValue(D07i_GCOL.C_JN5_DOC_DATE, "JN5_DOC_DATE")
      Call .SetValue(D07i_GCOL.C_JN5_BUDGET_YEAR, "JN5_BUDGET_YEAR")
      Call .SetValue(D07i_GCOL.C_JN5_FLAG_YEARLY, "JN5_FLAG_YEARLY")
      Call .SetValue(D07i_GCOL.C_JN5_D_ID, "JN5_D_ID")
      Call .SetValue(D07i_GCOL.C_OFF_P126_ID, "OFF_P126_ID")
      Call .SetValue(D07i_GCOL.C_OFF_EQ_TYPE_ID, "OFF_EQ_TYPE_ID")
      Call .SetValue(D07i_GCOL.C_OFF_EQ_TYPE_CODE, "OFF_EQ_TYPE_CODE")
      Call .SetValue(D07i_GCOL.C_OFF_EQ_TYPE_NAME, "OFF_EQ_TYPE_NAME")
      Call .SetValue(D07i_GCOL.C_ASSET_OFF_EQ_ID, "ASSET_OFF_EQ_ID")
      Call .SetValue(D07i_GCOL.C_ASSET_OFF_EQ_CODE, "ASSET_OFF_EQ_CODE")
      Call .SetValue(D07i_GCOL.C_ASSET_OFF_EQ_NAME, "ASSET_OFF_EQ_NAME")
      Call .SetValue(D07i_GCOL.C_OFF_EQ_ID, "OFF_EQ_ID")
      Call .SetValue(D07i_GCOL.C_OFF_EQ_NO, "OFF_EQ_NO")
      Call .SetValue(D07i_GCOL.C_OFF_EQ_PROPERTY, "OFF_EQ_PROPERTY")
      Call .SetValue(D07i_GCOL.C_OFF_EQ_MODEL, "OFF_EQ_MODEL")
      Call .SetValue(D07i_GCOL.C_OFF_EQ_SERIAL_NO, "OFF_EQ_SERIAL_NO")
      Call .SetValue(D07i_GCOL.C_UNIT_ID, "UNIT_ID")
      Call .SetValue(D07i_GCOL.C_UNIT_CODE, "UNIT_CODE")
      Call .SetValue(D07i_GCOL.C_UNIT_SHORT_NAME, "UNIT_SHORT_NAME")
      Call .SetValue(D07i_GCOL.C_OFF_EQ_MAKE_ID, "OFF_EQ_MAKE_ID")
      Call .SetValue(D07i_GCOL.C_OFF_EQ_MAKE_CODE, "OFF_EQ_MAKE_CODE")
      Call .SetValue(D07i_GCOL.C_OFF_EQ_MAKE_NAME, "OFF_EQ_MAKE_NAME")
      Call .SetValue(D07i_GCOL.C_UNIT_PRICE, "UNIT_PRICE")
      Call .SetValue(D07i_GCOL.C_QUANTITY, "QUANTITY")
      Call .SetValue(D07i_GCOL.C_LAST_SALES_PRICE, "LAST_SALES_PRICE")
      Call .SetValue(D07i_GCOL.C_CURRENT_PRICE, "CURRENT_PRICE")
      Call .SetValue(D07i_GCOL.C_PRICE_MIN, "PRICE_MIN")
      Call .SetValue(D07i_GCOL.C_PRICE_SALES, "PRICE_SALES")
      Call .SetValue(D07i_GCOL.C_REMARK, "REMARK")
      Call .SetValue(D07i_GCOL.C_CANCEL_ANN_FLAG_D, "CANCEL_ANN_FLAG_D")
      Call .SetValue(D07i_GCOL.C_CANCEL_ANN_REASON_D, "CANCEL_ANN_REASON_D")
      Call .SetValue(D07i_GCOL.C_FIX_PRICE_FLAG, "FIX_PRICE_FLAG")
      Call .SetValue(D07i_GCOL.C_DENY_FLAG, "DENY_FLAG")

      For i = 1 To lngRowCount
      
         pData(D07i_GCOL.C_ORDER_NO) = CStr(i)
      
         pData(D07i_GCOL.C_OFF_DISPOSAL_D_ID) = .GetValue(D07i_GCOL.C_OFF_DISPOSAL_D_ID)
         pData(D07i_GCOL.C_JN5_ID) = .GetValue(D07i_GCOL.C_JN5_ID)
         pData(D07i_GCOL.C_JN5_ORG_ID) = .GetValue(D07i_GCOL.C_JN5_ORG_ID)
         pData(D07i_GCOL.C_JN5_ORG_CODE) = .GetValue(D07i_GCOL.C_JN5_ORG_CODE)
         pData(D07i_GCOL.C_JN5_ORG_SUBCODE) = .GetValue(D07i_GCOL.C_JN5_ORG_SUBCODE)
         pData(D07i_GCOL.C_JN5_ORG_NAME) = .GetValue(D07i_GCOL.C_JN5_ORG_NAME)
         pData(D07i_GCOL.C_JN5_BUDGET_TYPE) = .GetValue(D07i_GCOL.C_JN5_BUDGET_TYPE)
         pData(D07i_GCOL.C_JN5_DOC_NO) = .GetValue(D07i_GCOL.C_JN5_DOC_NO)
         pData(D07i_GCOL.C_JN5_DOC_DATE) = .GetValue(D07i_GCOL.C_JN5_DOC_DATE)
         pData(D07i_GCOL.C_JN5_BUDGET_YEAR) = .GetValue(D07i_GCOL.C_JN5_BUDGET_YEAR)
         pData(D07i_GCOL.C_JN5_FLAG_YEARLY) = .GetValue(D07i_GCOL.C_JN5_FLAG_YEARLY)
         pData(D07i_GCOL.C_JN5_D_ID) = .GetValue(D07i_GCOL.C_JN5_D_ID)
         pData(D07i_GCOL.C_OFF_P126_ID) = .GetValue(D07i_GCOL.C_OFF_P126_ID)
         pData(D07i_GCOL.C_OFF_EQ_TYPE_ID) = .GetValue(D07i_GCOL.C_OFF_EQ_TYPE_ID)
         pData(D07i_GCOL.C_OFF_EQ_TYPE_CODE) = .GetValue(D07i_GCOL.C_OFF_EQ_TYPE_CODE)
         pData(D07i_GCOL.C_OFF_EQ_TYPE_NAME) = .GetValue(D07i_GCOL.C_OFF_EQ_TYPE_NAME)
         pData(D07i_GCOL.C_ASSET_OFF_EQ_ID) = .GetValue(D07i_GCOL.C_ASSET_OFF_EQ_ID)
         pData(D07i_GCOL.C_ASSET_OFF_EQ_CODE) = .GetValue(D07i_GCOL.C_ASSET_OFF_EQ_CODE)
         pData(D07i_GCOL.C_ASSET_OFF_EQ_NAME) = .GetValue(D07i_GCOL.C_ASSET_OFF_EQ_NAME)
         pData(D07i_GCOL.C_OFF_EQ_ID) = .GetValue(D07i_GCOL.C_OFF_EQ_ID)
         pData(D07i_GCOL.C_OFF_EQ_NO) = .GetValue(D07i_GCOL.C_OFF_EQ_NO)
         pData(D07i_GCOL.C_OFF_EQ_PROPERTY) = .GetValue(D07i_GCOL.C_OFF_EQ_PROPERTY)
         pData(D07i_GCOL.C_OFF_EQ_MODEL) = .GetValue(D07i_GCOL.C_OFF_EQ_MODEL)
         pData(D07i_GCOL.C_OFF_EQ_SERIAL_NO) = .GetValue(D07i_GCOL.C_OFF_EQ_SERIAL_NO)
         pData(D07i_GCOL.C_UNIT_ID) = .GetValue(D07i_GCOL.C_UNIT_ID)
         pData(D07i_GCOL.C_UNIT_CODE) = .GetValue(D07i_GCOL.C_UNIT_CODE)
         pData(D07i_GCOL.C_UNIT_SHORT_NAME) = .GetValue(D07i_GCOL.C_UNIT_SHORT_NAME)
         pData(D07i_GCOL.C_OFF_EQ_MAKE_ID) = .GetValue(D07i_GCOL.C_OFF_EQ_MAKE_ID)
         pData(D07i_GCOL.C_OFF_EQ_MAKE_CODE) = .GetValue(D07i_GCOL.C_OFF_EQ_MAKE_CODE)
         pData(D07i_GCOL.C_OFF_EQ_MAKE_NAME) = .GetValue(D07i_GCOL.C_OFF_EQ_MAKE_NAME)
         pData(D07i_GCOL.C_UNIT_PRICE) = Format_Number(.GetValue(D07i_GCOL.C_UNIT_PRICE))
         pData(D07i_GCOL.C_QUANTITY) = Format_Number(.GetValue(D07i_GCOL.C_QUANTITY), 0)
         pData(D07i_GCOL.C_LAST_SALES_PRICE) = Format_Number(.GetValue(D07i_GCOL.C_LAST_SALES_PRICE))
         pData(D07i_GCOL.C_CURRENT_PRICE) = Format_Number(.GetValue(D07i_GCOL.C_CURRENT_PRICE))
         pData(D07i_GCOL.C_PRICE_MIN) = Format_Number(.GetValue(D07i_GCOL.C_PRICE_MIN))
         pData(D07i_GCOL.C_PRICE_SALES) = Format_Number(.GetValue(D07i_GCOL.C_PRICE_SALES))
         pData(D07i_GCOL.C_REMARK) = .GetValue(D07i_GCOL.C_REMARK)
         pData(D07i_GCOL.C_CANCEL_ANN_FLAG_D) = .GetValue(D07i_GCOL.C_CANCEL_ANN_FLAG_D)
         pData(D07i_GCOL.C_CANCEL_ANN_REASON_D) = .GetValue(D07i_GCOL.C_CANCEL_ANN_REASON_D)
         pData(D07i_GCOL.C_FIX_PRICE_FLAG) = .GetValue(D07i_GCOL.C_FIX_PRICE_FLAG)
         pData(D07i_GCOL.C_DENY_FLAG) = .GetValue(D07i_GCOL.C_DENY_FLAG)
         
         If pData(D07i_GCOL.C_CANCEL_ANN_FLAG_D) = FLAG_Y Then
            pData(D07i_GCOL.C_CANCEL_ANN_FLAG_DISP) = CONST_Y_DETAIL
         Else
            pData(D07i_GCOL.C_CANCEL_ANN_FLAG_DISP) = CONST_N_DETAIL
         End If
      
         pData(D07i_GCOL.C_QUANTITY_DISP) = Format_Number(pData(D07i_GCOL.C_QUANTITY), 0)
         pData(D07i_GCOL.C_PRICE_MIN_DISP) = Format_Number(pData(D07i_GCOL.C_PRICE_MIN))
         pData(D07i_GCOL.C_CURRENT_PRICE_DISP) = Format_Number(pData(D07i_GCOL.C_CURRENT_PRICE))
         pData(D07i_GCOL.C_LAST_SALES_PRICE_DISP) = Format_Number(pData(D07i_GCOL.C_LAST_SALES_PRICE))
         pData(D07i_GCOL.C_PRICE_SALES_DISP) = Format_Number(pData(D07i_GCOL.C_PRICE_SALES))

         mCArray.Add pData
         
      Next i
   
   End With
   
   mCGridEx.Rebind
   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub DoSelectAll(ByVal mCase As Integer)
On Error GoTo ErrHandle

   Dim i As Long
   For i = 1 To mCArray.ItemCount
      mCArray.data(i, D07i_GCOL.C_CHECK_BOX) = mCase
   Next
   mCGridEx.Rebind
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoSelectAll")
   Err.Raise gErrhandler.LastErrNo, "DoSelectAll", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid()
   On Error GoTo ErrHandle
   Dim colNew As JSColumn
   Dim nCols As Long
   Dim aCols() As GXColumn
   Dim m_TotalWidth As Long
   
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   
   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(aCols, nCols, jgexCheckBox, jgexEditCheckBox, "เลือก", 1, jgexAlignCenter)
   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "ลำดับที่", 2, jgexAlignCenter)
   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "เลขที่ จน.5", 2, jgexAlignCenter)
   
   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "ชื่อประเภทครุภัณฑ์", 3, jgexAlignLeft) 'C_OFF_EQ_TYPE_NAME
   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "ยี่ห้อ", 3, jgexAlignLeft) 'C_OFF_EQ_TYPE_NAME
   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "ชื่อครุภัณฑ์สำนักงาน", 3, jgexAlignLeft) 'C_ASSET_OFF_EQ_NAME
   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "หมายเลขครุภัณฑ์", 3, jgexAlignLeft) 'C_ASSET_OFF_EQ_NAME

   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "จำนวน", 2, jgexAlignRight)
   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "ราคาประเมินขั้นต่ำ", 3, jgexAlignRight) 'C_PRICE_MIN
   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "ราคาที่เหลือในปัจจุบัน", 3, jgexAlignRight) 'C_CURRENT_PRICE
   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "ราคาขายทอดตลาดครั้งสุดท้าย", 3, jgexAlignRight) 'C_LAST_SALES_PRICE
   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "ราคาขายทอดตลาด", 3, jgexAlignRight) 'C_PRICE_SALE
   
   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "สถานะ", 3, jgexAlignCenter) 'C_CANCEL_ANN_FLAG_D
   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "เหตุผลที่ยกเลิก", 5, jgexAlignLeft) 'C_CANCEL_ANN_REASON_D
   
   m_TotalWidth = 20

   Call CrateGrid(grdData, aCols, m_TotalWidth)
   Call mCArray.init(D07i_GCOL.C_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   
   Call mCGridEx.Prompt_Clear
   Call mCGridEx.Prompt_Add(D07i_GCOL.C_CHECK_BOX + 1)
   grdData.AllowEdit = True
   
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   
   With grdData.Columns
      .Item(1).Width = 765
      .Item(2).Width = 1020
      .Item(3).Width = 1230
      .Item(4).Width = 1815
      .Item(5).Width = 1515
      .Item(6).Width = 2130
      .Item(7).Width = 1545
      .Item(8).Width = 1020
      .Item(9).Width = 1440
      .Item(10).Width = 1665
      .Item(11).Width = 2175
      .Item(12).Width = 1425
      .Item(13).Width = 1050
      .Item(14).Width = 3060
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function IsSelectedAll() As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim lngCount As Long
Dim COL As Variant

   IsSelectedAll = False
   
   lngCount = 0
   For Each COL In mCArray.ColumnData(D07i_GCOL.C_CHECK_BOX)
      If COL = CHECK_FALSE Then
         IsSelectedAll = False
         GoTo BEFORE_EXIT
      End If
   Next COL
   
   IsSelectedAll = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "IsSelectedAll")
   Err.Raise gErrhandler.LastErrNo, "IsSelectedAll", gErrhandler.LastErrMsg
End Function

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

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call InitForm_Style(Me, True, True, True)
   Call CenterForm(Me)
   Call InitGrid
   
   Call SetLocalMode(Initial)
   If Not LoadData Then GoTo BEFORE_EXIT
   Call SetLocalMode(Ready)

   mDialogResult = vbCancel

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
   
   If Not mCGridEx Is Nothing Then Set mCGridEx = Nothing
   If Not mCArray Is Nothing Then Set mCArray = Nothing
   Set frmEMSSD07i = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub OnGridCheckbox_Clicked()
On Error GoTo ErrHandle

   Dim iRow As Long: iRow = grdData.RowIndex(grdData.Row)
   
   mCArray(iRow, D07i_GCOL.C_CHECK_BOX) = grdData.value(D07i_GCOL.C_CHECK_BOX + 1)
   cmdOk.enabled = mCArray.FindPattern(D07i_GCOL.C_CHECK_BOX, "-1") > 0
   chkSelectAll.value = IIf(IsSelectedAll, vbChecked, vbUnchecked)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnGridCheckbox_Clicked")
   Err.Raise gErrhandler.LastErrNo, "OnGridCheckbox_Clicked", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode(Optional enScrMode As Enum_ScrMode = Ready)
On Error GoTo ErrHandle

   Select Case enScrMode
      Case Initial
         grdData.enabled = False
         cmdOk.enabled = False
      Case Ready
         grdData.enabled = True
         cmdOk.enabled = mCArray.FindPattern(D07i_GCOL.C_CHECK_BOX, "-1") > 0
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub chkSelectAll_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If chkSelectAll.value Then
      Call DoSelectAll(-1)
   Else
      Call DoSelectAll(0)
   End If
   
   Call OnGridCheckbox_Clicked
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "ChkSelect_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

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

Private Sub cmdOk_Click()
   On Error GoTo ErrHandle
   
   mDialogResult = vbOK
   Me.Hide

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdExit_Click", gErrhandler.LastErrMsg
End Sub

Private Sub grdData_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call OnGridCheckbox_Clicked

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
