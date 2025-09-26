VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSSD06i 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาจน. 5"
   ClientHeight    =   5340
   ClientLeft      =   2685
   ClientTop       =   2070
   ClientWidth     =   8385
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5340
   ScaleWidth      =   8385
   Begin VB.CheckBox chkSelectAll 
      Caption         =   "เลือกทั้งหมด"
      Height          =   225
      Left            =   60
      TabIndex        =   4
      Top             =   1320
      Width           =   225
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1155
      Left            =   60
      TabIndex        =   8
      Top             =   120
      Width           =   8235
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   375
         Left            =   6780
         TabIndex        =   2
         Top             =   240
         Width           =   1335
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   375
         Left            =   6780
         TabIndex        =   3
         Top             =   645
         Width           =   1335
      End
      Begin EMS.SmartTextBox txtDocNo 
         Height          =   315
         Left            =   5220
         TabIndex        =   1
         Top             =   435
         Width           =   1425
         _ExtentX        =   2514
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
         MaxValue        =   0
         MaxLength       =   40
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
      Begin EMS.SmartTextBox txtYear 
         Height          =   315
         Left            =   2025
         TabIndex        =   0
         Top             =   450
         Width           =   705
         _ExtentX        =   1244
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
         InputStyle      =   1
         MaxValue        =   0
         MaxLength       =   4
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
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ประจำปีงบประมาณ "
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   645
         TabIndex        =   10
         Top             =   495
         Width           =   1350
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่บันทึกข้อความ จน.5 "
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3345
         TabIndex        =   9
         Top             =   480
         Width           =   1785
      End
   End
   Begin VB.CommandButton cmdOk 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   60
      TabIndex        =   6
      Top             =   4860
      Width           =   1230
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   7080
      TabIndex        =   7
      Top             =   4860
      Width           =   1230
   End
   Begin GridEX20.GridEX grdData 
      Height          =   3225
      Left            =   60
      TabIndex        =   5
      Top             =   1575
      Width           =   8205
      _ExtentX        =   14473
      _ExtentY        =   5689
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      HideSelection   =   2
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      AllowEdit       =   0   'False
      BorderStyle     =   2
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSSD06i.frx":0000
      FormatStyle(2)  =   "frmEMSSD06i.frx":015C
      FormatStyle(3)  =   "frmEMSSD06i.frx":020C
      FormatStyle(4)  =   "frmEMSSD06i.frx":02C0
      FormatStyle(5)  =   "frmEMSSD06i.frx":0398
      FormatStyle(6)  =   "frmEMSSD06i.frx":0450
      ImageCount      =   0
      PrinterProperties=   "frmEMSSD06i.frx":0530
   End
   Begin VB.Label lblSelectAll 
      AutoSize        =   -1  'True
      BackColor       =   &H00C0E0FF&
      BackStyle       =   0  'Transparent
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
      Left            =   360
      MouseIcon       =   "frmEMSSD06i.frx":0708
      MousePointer    =   99  'Custom
      TabIndex        =   11
      Top             =   1320
      Width           =   900
   End
End
Attribute VB_Name = "frmEMSSD06i"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSSD06i"
Private Const TITLE_NAME = "ค้นหาเลขที่บันทึกข้อความ จน.5"
Private Const SCREEN_ID = "EMSSD06i"

Private Const CHK_TRUE = "-1"
Private Const CHK_FALSE = "0"

Private mCArray As CgrdArray
Private mCGArray As CgrdArray
Private mCGridEx As CGridEX

Private mServiceName As String
Private mDlgResult As VbMsgBoxResult
Private mDisposalMethodID As String
Private mProductType As String

Private Enum GCOL
   C_CHECKBOX = 0
   C_JN5_ID
   C_JN5_D_ID
   C_BUDGET_YEAR
   C_DOC_NO
   C_DOC_DATE
   C_OFF_EQ_NO
   C_OFF_EQ_TYPE_CODE
   C_OFF_EQ_TYPE_NAME
   C_OFF_EQ_MAKE_NAME
   C_CURRENT_PRICE
   C_LAST_SALES_PRICE
   C_COUNT
End Enum

Public Property Let lDisposalMethodID(pValue As String)
   mDisposalMethodID = pValue
End Property

Public Property Let ProductType(pValue As String)
   mProductType = pValue
End Property

Public Property Get gDialogResult() As VbMsgBoxResult
   gDialogResult = mDlgResult
End Property

Public Sub ClearScreen()
   On Error GoTo ErrHandle

   txtDocNo.Text = ""
   txtYear.Text = ""

   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGArray.Clear
      mCGridEx.Rebind
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearScreen")
   Err.Raise gErrhandler.LastErrNo, "ClearScreen", gErrhandler.LastErrMsg
End Sub

Public Function GetGridArray(ByRef mArr As CgrdArray) As Boolean
On Error GoTo ErrHandle
Dim i As Long

   GetGridArray = False

   For i = 1 To mCGArray.ItemCount
      If mCArray(i, D06i_GCOL.C_JN5_D_ID) = mCGArray(i, GCOL.C_JN5_D_ID) Then
         mCArray(i, D06i_GCOL.C_CHECKBOX) = mCGArray(i, GCOL.C_CHECKBOX)
      End If
   Next i

   If Not CloneCGridArray_EX(mCArray, mArr, , OPT_EQUAL, D06i_GCOL.C_CHECKBOX, CHK_TRUE) Then GoTo BEFORE_EXIT

   GetGridArray = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetGridArray")
   Err.Raise gErrhandler.LastErrNo, "GetGridArray", gErrhandler.LastErrMsg
End Function

Private Sub DoExit()
   On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub DoSelectAll()
On Error GoTo ErrHandle
Dim i As Long

   For i = 1 To mCGArray.ItemCount
      mCGArray(i, GCOL.C_CHECKBOX) = IIf(chkSelectAll.value = vbChecked, CHK_TRUE, CHK_FALSE)
      cmdOk.enabled = IIf(chkSelectAll.value = vbChecked, True, False)
      ' CHK_TRUE(-1) = vbChecked of JanusGrid
      ' CHK_FALSE(0) = vbUnchecked of JanusGrid
   Next i

   mCGridEx.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoSelectAll")
   Err.Raise gErrhandler.LastErrNo, "DoSelectAll", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid()
   On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   Dim i As Long

   Set mCArray = New CgrdArray
   Set mCGArray = New CgrdArray
   Set mCGridEx = New CGridEX

   Call Grid_Init_Default(grdData, True, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "เลือก", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "JN5_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "JN5_D_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบประมาณ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่บันทึกข้อความ จน.5", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำ", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขครุภัณฑ์", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสครุภัณฑ์", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อครุภัณฑ์", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อยี่ห้อ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาที่เหลือในปัจจุบัน", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาขายทอดตลาดครั้งสุดท้าย", 3, jgexAlignRight)

   m_TotalWidth = 25

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(D06i_GCOL.C_COUNT)
   Call mCGArray.init(GCOL.C_COUNT)
   Call mCGridEx.InitObject(grdData, mCGArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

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
   For Each COL In mCGArray.ColumnData(GCOL.C_CHECKBOX)
      If COL = CStr(CHK_TRUE) Then
         lngCount = lngCount + 1
      End If
   Next COL

   IsSelectedAll = IIf(lngCount = mCGArray.ItemCount, True, False)

   If lngCount = 0 Then
      cmdOk.enabled = False
   Else
      cmdOk.enabled = True
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "IsSelectedAll")
   Err.Raise gErrhandler.LastErrNo, "IsSelectedAll", gErrhandler.LastErrMsg
End Function

Private Function LoadData() As Boolean
   On Error GoTo ErrHandle
   Dim lngSin As Long
   Dim lngSout As Long
   Dim sServiceName As String

   Dim lngRowCount As Long, lngI As Long
   Dim i As Long
   Dim pData() As String
   Dim cls As clsPipeData

   Dim sBudgetYear As String
   Dim sJN5_NO As String

   LoadData = False
   mCArray.Clear
   mCGArray.Clear

   sBudgetYear = Trim$(txtYear.Text)
   sJN5_NO = Trim$(txtDocNo.Text)

   ' Call Service Staff -----------------------------------
   sServiceName = "E13_LstJN5ForDisposal"

   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "PRODUCT_TYPE", mProductType) Then GoTo BEFORE_EXIT

   If sBudgetYear <> "" Then
      If Not SASDAddVar(gSaSc, lngSin, "BUDGET_YEAR", sBudgetYear) Then GoTo BEFORE_EXIT
   End If

   If sJN5_NO <> "" Then
      If Not SASDAddVar(gSaSc, lngSin, "DOC_NO", sJN5_NO) Then GoTo BEFORE_EXIT
   End If

   If mDisposalMethodID <> "" Then
      If Not SASDAddVar(gSaSc, lngSin, "DISPOSAL_METHOD_ID", mDisposalMethodID) Then GoTo BEFORE_EXIT
   Else
      Call MsgBox("Coding << BUG >> ไม่มีการส่ง DisposalMethodID มายัง Lookup", vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If

   If Not modUtil.CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT

   lngRowCount = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT"))
   If lngRowCount = 0 Then GoTo BEFORE_EXIT

   ReDim pData(D06i_GCOL.C_COUNT) As String
   Set cls = New clsPipeData
   With cls

      If Not .init(gSaSc, ColumnPipe, lngRowCount, D06i_GCOL.C_COUNT, lngSout) Then GoTo BEFORE_EXIT

      Call .SetValue(D06i_GCOL.C_JN5_ID, "JN5_ID")
      Call .SetValue(D06i_GCOL.C_ORG_ID, "ORG_ID")
      Call .SetValue(D06i_GCOL.C_ORG_CODE, "ORG_CODE")
      Call .SetValue(D06i_GCOL.C_ORG_SUBCODE, "ORG_SUBCODE")
      Call .SetValue(D06i_GCOL.C_ORG_NAME, "ORG_NAME")
      Call .SetValue(D06i_GCOL.C_BUDGET_TYPE, "BUDGET_TYPE")
      Call .SetValue(D06i_GCOL.C_DOC_NO, "DOC_NO")
      Call .SetValue(D06i_GCOL.C_DOC_DATE, "DOC_DATE")
      Call .SetValue(D06i_GCOL.C_BUDGET_YEAR, "BUDGET_YEAR")
      Call .SetValue(D06i_GCOL.C_FLAG_YEARLY, "FLAG_YEARLY")
      Call .SetValue(D06i_GCOL.C_JN6_DOC_DATE, "JN6_DOC_DATE")
      Call .SetValue(D06i_GCOL.C_FLAG_APPROVE, "FLAG_APPROVE")
      Call .SetValue(D06i_GCOL.C_APPROVE_DATE, "APPROVE_DATE")
      Call .SetValue(D06i_GCOL.C_JN5_D_ID, "JN5_D_ID")

      Select Case mProductType
         Case PRODUCT_TYPE_OFFICE
            Call .SetValue(D06i_GCOL.C_OFF_EQ_TYPE_ID, "OFF_EQ_TYPE_ID")
            Call .SetValue(D06i_GCOL.C_OFF_EQ_TYPE_CODE, "OFF_EQ_TYPE_CODE")
            Call .SetValue(D06i_GCOL.C_OFF_EQ_TYPE_NAME, "OFF_EQ_TYPE_NAME")
            Call .SetValue(D06i_GCOL.C_ASSET_OFF_EQ_ID, "ASSET_OFF_EQ_ID")
            Call .SetValue(D06i_GCOL.C_ASSET_OFF_EQ_CODE, "ASSET_OFF_EQ_CODE")
            Call .SetValue(D06i_GCOL.C_ASSET_OFF_EQ_NAME, "ASSET_OFF_EQ_NAME")
            Call .SetValue(D06i_GCOL.C_OFF_EQ_ID, "OFF_EQ_ID")
            Call .SetValue(D06i_GCOL.C_OFF_EQ_NO, "OFF_EQ_NO")
            Call .SetValue(D06i_GCOL.C_OFF_EQ_PROPERTY, "OFF_EQ_PROPERTY")
            Call .SetValue(D06i_GCOL.C_OFF_EQ_MODEL, "OFF_EQ_MODEL")
            Call .SetValue(D06i_GCOL.C_OFF_EQ_SERIAL_NO, "OFF_EQ_SERIAL_NO")
            Call .SetValue(D06i_GCOL.C_UNIT_ID, "UNIT_ID")
            Call .SetValue(D06i_GCOL.C_UNIT_CODE, "UNIT_CODE")
            Call .SetValue(D06i_GCOL.C_UNIT_SHORT_NAME, "UNIT_SHORT_NAME")
            Call .SetValue(D06i_GCOL.C_OFF_EQ_MAKE_ID, "OFF_EQ_MAKE_ID")
            Call .SetValue(D06i_GCOL.C_OFF_EQ_MAKE_CODE, "OFF_EQ_MAKE_CODE")
            Call .SetValue(D06i_GCOL.C_OFF_EQ_MAKE_NAME, "OFF_EQ_MAKE_NAME")

         Case PRODUCT_TYPE_SURVEY
            Call .SetValue(D06i_GCOL.C_OFF_EQ_TYPE_ID, "SURVEY_TYPE_ID")
            Call .SetValue(D06i_GCOL.C_OFF_EQ_TYPE_CODE, "SURVEY_TYPE_CODE")
            Call .SetValue(D06i_GCOL.C_OFF_EQ_TYPE_NAME, "SURVEY_TYPE_NAME")
            Call .SetValue(D06i_GCOL.C_ASSET_OFF_EQ_ID, "ASSET_SURVEY_ID")
            Call .SetValue(D06i_GCOL.C_ASSET_OFF_EQ_CODE, "ASSET_SURVEY_CODE")
            Call .SetValue(D06i_GCOL.C_ASSET_OFF_EQ_NAME, "ASSET_SURVEY_NAME")
            Call .SetValue(D06i_GCOL.C_OFF_EQ_ID, "SURVEY_ID")
            Call .SetValue(D06i_GCOL.C_OFF_EQ_NO, "SURVEY_NO")
            Call .SetValue(D06i_GCOL.C_OFF_EQ_PROPERTY, "PROPERTY_DESC")
            Call .SetValue(D06i_GCOL.C_OFF_EQ_MODEL, "MODEL_DESC")
            Call .SetValue(D06i_GCOL.C_OFF_EQ_SERIAL_NO, "SERIAL_NO")
            Call .SetValue(D06i_GCOL.C_UNIT_ID, "UNIT_ID")
            Call .SetValue(D06i_GCOL.C_UNIT_CODE, "UNIT_CODE")
            Call .SetValue(D06i_GCOL.C_UNIT_SHORT_NAME, "UNIT_NAME")
            Call .SetValue(D06i_GCOL.C_OFF_EQ_MAKE_ID, "MAKE_ID")
            Call .SetValue(D06i_GCOL.C_OFF_EQ_MAKE_CODE, "MAKE_CODE")
            Call .SetValue(D06i_GCOL.C_OFF_EQ_MAKE_NAME, "MAKE_NAME")
      End Select

      Call .SetValue(D06i_GCOL.C_UNIT_PRICE, "UNIT_PRICE")
      Call .SetValue(D06i_GCOL.C_QUANTITY, "QUANTITY")
      Call .SetValue(D06i_GCOL.C_FLAG_DISPOSAL, "FLAG_DISPOSAL")
      Call .SetValue(D06i_GCOL.C_LAST_SALES_PRICE, "LAST_SALES_PRICE")
      Call .SetValue(D06i_GCOL.C_CURRENT_PRICE, "CURRENT_PRICE")
      Call .SetValue(D06i_GCOL.C_OPINION_REMARK, "OPINION_REMARK")
      Call .SetValue(D06i_GCOL.C_FLAG_APPROVE_D, "FLAG_APPROVE_D")
      Call .SetValue(D06i_GCOL.C_FLAG_CONFIRM_DISPOSAL, "FLAG_CONFIRM_DISPOSAL")
      Call .SetValue(D06i_GCOL.C_DISPOSAL_METHOD_ID, "DISPOSAL_METHOD_ID")
      Call .SetValue(D06i_GCOL.C_DISPOSAL_METHOD_CODE, "DISPOSAL_METHOD_CODE")
      Call .SetValue(D06i_GCOL.C_DISPOSAL_METHOD_NAME, "DISPOSAL_METHOD_NAME")

      For lngI = 1 To lngRowCount

         pData(D06i_GCOL.C_JN5_ID) = .GetValue(D06i_GCOL.C_JN5_ID)
         pData(D06i_GCOL.C_ORG_ID) = .GetValue(D06i_GCOL.C_ORG_ID)
         pData(D06i_GCOL.C_ORG_CODE) = .GetValue(D06i_GCOL.C_ORG_CODE)
         pData(D06i_GCOL.C_ORG_SUBCODE) = .GetValue(D06i_GCOL.C_ORG_SUBCODE)
         pData(D06i_GCOL.C_ORG_NAME) = .GetValue(D06i_GCOL.C_ORG_NAME)
         pData(D06i_GCOL.C_BUDGET_TYPE) = .GetValue(D06i_GCOL.C_BUDGET_TYPE)
         pData(D06i_GCOL.C_DOC_NO) = .GetValue(D06i_GCOL.C_DOC_NO)
         pData(D06i_GCOL.C_DOC_DATE) = .GetValue(D06i_GCOL.C_DOC_DATE)
         pData(D06i_GCOL.C_DOC_DATE_DISP) = ThaiDate(pData(D06i_GCOL.C_DOC_DATE))
         pData(D06i_GCOL.C_BUDGET_YEAR) = .GetValue(D06i_GCOL.C_BUDGET_YEAR)
         pData(D06i_GCOL.C_FLAG_YEARLY) = .GetValue(D06i_GCOL.C_FLAG_YEARLY)
         pData(D06i_GCOL.C_JN6_DOC_DATE) = .GetValue(D06i_GCOL.C_JN6_DOC_DATE)
         pData(D06i_GCOL.C_FLAG_APPROVE) = .GetValue(D06i_GCOL.C_FLAG_APPROVE)
         pData(D06i_GCOL.C_APPROVE_DATE) = .GetValue(D06i_GCOL.C_APPROVE_DATE)
         pData(D06i_GCOL.C_JN5_D_ID) = .GetValue(D06i_GCOL.C_JN5_D_ID)
         pData(D06i_GCOL.C_OFF_EQ_TYPE_ID) = .GetValue(D06i_GCOL.C_OFF_EQ_TYPE_ID)
         pData(D06i_GCOL.C_OFF_EQ_TYPE_CODE) = .GetValue(D06i_GCOL.C_OFF_EQ_TYPE_CODE)
         pData(D06i_GCOL.C_OFF_EQ_TYPE_NAME) = .GetValue(D06i_GCOL.C_OFF_EQ_TYPE_NAME)
         pData(D06i_GCOL.C_ASSET_OFF_EQ_ID) = .GetValue(D06i_GCOL.C_ASSET_OFF_EQ_ID)
         pData(D06i_GCOL.C_ASSET_OFF_EQ_CODE) = .GetValue(D06i_GCOL.C_ASSET_OFF_EQ_CODE)
         pData(D06i_GCOL.C_ASSET_OFF_EQ_NAME) = .GetValue(D06i_GCOL.C_ASSET_OFF_EQ_NAME)
         pData(D06i_GCOL.C_OFF_EQ_ID) = .GetValue(D06i_GCOL.C_OFF_EQ_ID)
         pData(D06i_GCOL.C_OFF_EQ_NO) = .GetValue(D06i_GCOL.C_OFF_EQ_NO)
         pData(D06i_GCOL.C_OFF_EQ_PROPERTY) = .GetValue(D06i_GCOL.C_OFF_EQ_PROPERTY)
         pData(D06i_GCOL.C_OFF_EQ_MODEL) = .GetValue(D06i_GCOL.C_OFF_EQ_MODEL)
         pData(D06i_GCOL.C_OFF_EQ_SERIAL_NO) = .GetValue(D06i_GCOL.C_OFF_EQ_SERIAL_NO)
         pData(D06i_GCOL.C_UNIT_ID) = .GetValue(D06i_GCOL.C_UNIT_ID)
         pData(D06i_GCOL.C_UNIT_CODE) = .GetValue(D06i_GCOL.C_UNIT_CODE)
         pData(D06i_GCOL.C_UNIT_SHORT_NAME) = .GetValue(D06i_GCOL.C_UNIT_SHORT_NAME)
         pData(D06i_GCOL.C_OFF_EQ_MAKE_ID) = .GetValue(D06i_GCOL.C_OFF_EQ_MAKE_ID)
         pData(D06i_GCOL.C_OFF_EQ_MAKE_CODE) = .GetValue(D06i_GCOL.C_OFF_EQ_MAKE_CODE)
         pData(D06i_GCOL.C_OFF_EQ_MAKE_NAME) = .GetValue(D06i_GCOL.C_OFF_EQ_MAKE_NAME)

         pData(D06i_GCOL.C_FLAG_DISPOSAL) = .GetValue(D06i_GCOL.C_FLAG_DISPOSAL)

         pData(D06i_GCOL.C_UNIT_PRICE) = Format_Number(.GetValue(D06i_GCOL.C_UNIT_PRICE))
         pData(D06i_GCOL.C_QUANTITY) = Format_Number(.GetValue(D06i_GCOL.C_QUANTITY), 0)
         pData(D06i_GCOL.C_LAST_SALES_PRICE) = Format_Number(.GetValue(D06i_GCOL.C_LAST_SALES_PRICE))
         pData(D06i_GCOL.C_CURRENT_PRICE) = Format_Number(.GetValue(D06i_GCOL.C_CURRENT_PRICE))

         pData(D06i_GCOL.C_OPINION_REMARK) = .GetValue(D06i_GCOL.C_OPINION_REMARK)
         pData(D06i_GCOL.C_FLAG_APPROVE_D) = .GetValue(D06i_GCOL.C_FLAG_APPROVE_D)
         pData(D06i_GCOL.C_FLAG_CONFIRM_DISPOSAL) = .GetValue(D06i_GCOL.C_FLAG_CONFIRM_DISPOSAL)

         pData(D06i_GCOL.C_DISPOSAL_METHOD_ID) = .GetValue(D06i_GCOL.C_DISPOSAL_METHOD_ID)
         pData(D06i_GCOL.C_DISPOSAL_METHOD_CODE) = .GetValue(D06i_GCOL.C_DISPOSAL_METHOD_CODE)
         pData(D06i_GCOL.C_DISPOSAL_METHOD_NAME) = .GetValue(D06i_GCOL.C_DISPOSAL_METHOD_NAME)

         mCArray.Add pData
      Next lngI

   End With

   ReDim pData(GCOL.C_COUNT) As String

   For i = 1 To mCArray.ItemCount
      pData(GCOL.C_JN5_ID) = mCArray(i, D06i_GCOL.C_JN5_ID)
      pData(GCOL.C_JN5_D_ID) = mCArray(i, D06i_GCOL.C_JN5_D_ID)
      pData(GCOL.C_BUDGET_YEAR) = mCArray(i, D06i_GCOL.C_BUDGET_YEAR)
      pData(GCOL.C_DOC_NO) = mCArray(i, D06i_GCOL.C_DOC_NO)
      pData(GCOL.C_DOC_DATE) = mCArray(i, D06i_GCOL.C_DOC_DATE_DISP)
      pData(GCOL.C_OFF_EQ_NO) = mCArray(i, D06i_GCOL.C_OFF_EQ_NO)
      pData(GCOL.C_OFF_EQ_TYPE_CODE) = mCArray(i, D06i_GCOL.C_OFF_EQ_TYPE_CODE)
      pData(GCOL.C_OFF_EQ_TYPE_NAME) = mCArray(i, D06i_GCOL.C_OFF_EQ_TYPE_NAME)
      pData(GCOL.C_OFF_EQ_MAKE_NAME) = mCArray(i, D06i_GCOL.C_OFF_EQ_MAKE_NAME)
      pData(GCOL.C_CURRENT_PRICE) = mCArray(i, D06i_GCOL.C_CURRENT_PRICE)
      pData(GCOL.C_LAST_SALES_PRICE) = mCArray(i, D06i_GCOL.C_LAST_SALES_PRICE)

      mCGArray.Add pData
   Next i

   mCGridEx.Rebind

   LoadData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub SetLocalMode(ScrMode As Enum_ScrMode)
On Error GoTo ErrHandle

   Call mCGridEx.Prompt_Clear
   Select Case ScrMode
      Case Initial

         cmdOk.enabled = False
         grdData.enabled = False
         grdData.AllowEdit = False

      Case Ready

         cmdOk.enabled = False
         grdData.enabled = True

         mCGridEx.Prompt_Add GCOL.C_CHECKBOX + 1
         grdData.AllowEdit = True

   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
   On Error GoTo ErrHandle

   ValidateData = False

   If Trim$(txtYear.Text) = "" And Trim$(txtDocNo.Text) = "" Then
      Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtYear.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not Validate_Year(txtYear, False) Then
      mLock.UnlockUI
      txtYear.SetFocus
      GoTo BEFORE_EXIT
   End If

   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub Form_Activate()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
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
   Call mLock.init(Me)
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call InitForm_Style(Me, True, True, True)
   Call SET_UI
   Call InitGrid

   Call ClearScreen
   Call SetLocalMode(Initial)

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

   If Not mCArray Is Nothing Then Set mCArray = Nothing
   If Not mCGArray Is Nothing Then Set mCGArray = Nothing
   If Not mCGridEx Is Nothing Then Set mCGridEx = Nothing
   If Not mLock Is Nothing Then Set mLock = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Sub GrdData_Checkbox_Clicked()
   On Error GoTo ErrHandle
   Dim iRow As Long

   iRow = grdData.RowIndex(grdData.Row)

   If val(grdData.value(GCOL.C_CHECKBOX + 1)) <> 0 Then
      mCGArray(iRow, GCOL.C_CHECKBOX) = CHK_TRUE
   Else
      mCGArray(iRow, GCOL.C_CHECKBOX) = CHK_FALSE
   End If

   chkSelectAll.value = IIf(IsSelectedAll, vbChecked, vbUnchecked)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GrdData_Checkbox_Clicked")
   Err.Raise gErrhandler.LastErrNo, "GrdData_Checkbox_Clicked", gErrhandler.LastErrMsg
End Sub

Private Sub SET_UI()
   On Error GoTo ErrHandle

   Call CenterForm(Me)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SET_UI")
   Err.Raise gErrhandler.LastErrNo, "SET_UI", gErrhandler.LastErrMsg
End Sub

Private Sub chkSelectAll_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call DoSelectAll

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkSelectAll_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClear_Click()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call ClearScreen
   Call SetLocalMode(Initial)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
   On Error GoTo ErrHandle

   mDlgResult = vbCancel
   Call DoExit

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdExit_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdOk_Click()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If mCGArray.ItemCount > 0 Then
      mDlgResult = vbOK
      Me.Hide
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOk_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSearch_Click()
   On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not LoadData Then GoTo BEFORE_EXIT

   Call SetLocalMode(Ready)

   mLock.UnlockUI
   If grdData.Visible And grdData.EditMode Then
      grdData.SetFocus
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_Change()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call GrdData_Checkbox_Clicked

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

Private Sub txtDocNo_Change()
   On Error GoTo ErrHandle

   mCArray.Clear
   mCGArray.Clear
   mCGridEx.Rebind
   Call SetLocalMode(Initial)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_Change()
   On Error GoTo ErrHandle

   mCArray.Clear
   mCGArray.Clear
   mCGridEx.Rebind
   Call SetLocalMode(Initial)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
