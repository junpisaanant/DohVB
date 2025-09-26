VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS351 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7050
   ClientLeft      =   1860
   ClientTop       =   1890
   ClientWidth     =   11655
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7050
   ScaleWidth      =   11655
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "Frame3"
      Height          =   1095
      Left            =   0
      TabIndex        =   7
      Top             =   0
      Width           =   11655
      Begin VB.Label lblTo 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "เลือกหน่วยบริการหล่อลื่น/รถบริการหล่อลื่นเพื่อบันทึกการรับจ่ายน้ำมัน"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   14.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   435
         Left            =   60
         TabIndex        =   8
         Top             =   360
         Width           =   11535
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   4995
      Left            =   60
      TabIndex        =   0
      Top             =   1140
      Width           =   11535
      Begin GridEX20.GridEX grdData 
         Height          =   3735
         Left            =   780
         TabIndex        =   1
         Top             =   180
         Width           =   9915
         _ExtentX        =   17489
         _ExtentY        =   6588
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         HideSelection   =   2
         MethodHoldFields=   -1  'True
         AllowColumnDrag =   0   'False
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         DataMode        =   99
         FontSize        =   12
         GridLines       =   0
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   4
         Column(1)       =   "frmEMSS351.frx":0000
         Column(2)       =   "frmEMSS351.frx":0110
         Column(3)       =   "frmEMSS351.frx":0228
         Column(4)       =   "frmEMSS351.frx":0334
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmEMSS351.frx":0468
         FormatStyle(2)  =   "frmEMSS351.frx":0548
         FormatStyle(3)  =   "frmEMSS351.frx":06A4
         FormatStyle(4)  =   "frmEMSS351.frx":0754
         FormatStyle(5)  =   "frmEMSS351.frx":0808
         FormatStyle(6)  =   "frmEMSS351.frx":08E0
         ImageCount      =   0
         PrinterProperties=   "frmEMSS351.frx":0998
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Height          =   795
         Left            =   240
         TabIndex        =   2
         Top             =   4020
         Width           =   10935
         Begin VB.CommandButton cmdPetrolStock 
            Caption         =   "โอนใบรับ-จ่ายน้ำมัน เลขที่ .........................."
            Height          =   330
            Left            =   3480
            TabIndex        =   4
            Top             =   300
            Width           =   4100
         End
         Begin VB.CommandButton cmdRequest 
            Caption         =   "แสดงรายละเอียดใบสั่ง-จ่ายน้ำมัน"
            Height          =   330
            Left            =   8010
            TabIndex        =   5
            Top             =   300
            Width           =   2595
         End
         Begin VB.CommandButton cmdPetrol 
            Caption         =   "แสดงรายละเอียดใบรับ-จ่ายน้ำมัน"
            Height          =   330
            Left            =   420
            TabIndex        =   3
            Top             =   300
            Width           =   2595
         End
      End
   End
   Begin VB.CommandButton cmdExit 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ออก"
      Height          =   300
      Left            =   10440
      TabIndex        =   6
      Top             =   6630
      Width           =   1100
   End
End
Attribute VB_Name = "frmEMSS351"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const CONST_COL_COUNT = 10

Private Const CONST_STOCK = 0
Private Const CONST_YEAR_MONTH_DOC_NO = 1
Private Const CONST_UNCUT_PETROL_REQ_SHOW = 2
Private Const CONST_STOCK_TYPE = 3
Private Const CONST_STOCK_DESC = 4
Private Const CONST_DOH_ID = 5
Private Const CONST_PETROL_CONTROL_ID = 6
Private Const CONST_YEAR_MONTH = 7
Private Const CONST_DOC_NO = 8
Private Const CONST_UNCUT_PETROL_REQ = 9

Private mCArray As CGrdArray
Private mCGridEx As CGridEX

Private mDohId_Des As String
Private mRecordCount As Long

Private mScreenNo As String
Private Const MODULE_NAME = "frmEMSS351"
Private mLock As New clsLockUI
Private Const TITLE_NAME = "การรับ-จ่ายน้ำมันหล่อลื่น"

Private Sub cmdPetrol_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SelectPetrolStock

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPetrol_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPetrolStock_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim blnSelect As Boolean
   Dim strDohNo As String
   Dim strDohId As String

   If grdData.row <= 0 Then
      GoTo BEFORE_EXIT
   End If
   
   frmEMSS351a.DohID = mCArray(grdData.row, CONST_DOH_ID)
   frmEMSS351a.show vbModal
      blnSelect = frmEMSS351a.Selected
      strDohId = frmEMSS351a.DohID
      strDohNo = frmEMSS351a.DohNo
   Unload frmEMSS351a

   If blnSelect Then

      If MsgBox("ยืนยันโอนน้ำมันไปยังรถบริการ " & strDohNo, vbQuestion + vbYesNo + vbDefaultButton1, MSG_TITLE_QUESTION) = vbNo Then
         GoTo BEFORE_EXIT
      End If
      mDohId_Des = strDohId
      
      If Not UpdateTransPetrolStock Then
         GoTo BEFORE_EXIT
      End If
      If Not ListPetrolStock Then
         GoTo BEFORE_EXIT
      End If
      
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPetrolStock_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function UpdateTransPetrolStock() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   
   Dim strDohId_Src As String

   UpdateTransPetrolStock = False
   
   strServiceName = "E3_UpdTransPetrolStock"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   strDohId_Src = mCArray.data(grdData.RowIndex(grdData.row), CONST_DOH_ID)
   If Not SASDAddVar(gSASc, lngSin, "DOH_ID_SRC", strDohId_Src) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOH_ID_DEST", mDohId_Des) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Update(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDFree(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   UpdateTransPetrolStock = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateTransPetrolStock")
   err.Raise gErrhandler.LastErrNo, "UpdateTransPetrolStock", gErrhandler.LastErrMsg
End Function

Private Sub cmdRequest_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SelectPetrolRequest

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdRequest_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SelectPetrolRequest()
On Error GoTo ErrHandle

   Dim strStock As String
   Dim strDoh As String
   Dim strStockType As String
   Dim strStockDesc As String

   If grdData.row <= 0 Then
      GoTo BEFORE_EXIT
   End If

   strStockType = mCArray.data(grdData.RowIndex(grdData.row), CONST_STOCK_TYPE)
   strStock = GetServiceTypeDesc2(strStockType)
   If strStockType = SEVICE_TYPE_CAR_FLAG Then
      strStockDesc = mCArray.data(grdData.RowIndex(grdData.row), CONST_STOCK_DESC)
      If Len(strStockDesc) = gBudgetEquipType.Gov_DOH_NO_Lenght Then
         strStockDesc = FormatMask(strStockDesc, gConstMachineMask8)
      ElseIf Len(strStockDesc) = gBudgetEquipType.NonGov_DOH_NO_Lenght Then
         strStockDesc = FormatMask(strStockDesc, gConstMachineMask9)
      End If
      strStock = strStock & " " & strStockDesc
   End If
   
   frmEMSS353.DocNo = mCArray.data(grdData.RowIndex(grdData.row), CONST_UNCUT_PETROL_REQ)
   frmEMSS353.DohIdCar = mCArray.data(grdData.RowIndex(grdData.row), CONST_DOH_ID)
   frmEMSS353.PetrolControlID = mCArray.data(grdData.RowIndex(grdData.row), CONST_PETROL_CONTROL_ID)
   frmEMSS353.ServiceType = strStockType
   frmEMSS353.LetYearMonth = mCArray.data(grdData.RowIndex(grdData.row), CONST_YEAR_MONTH)
   frmEMSS353.HeaderCaption = strStock
   
   frmEMSS353.FromControl = True
   Call Openform_Child(frmEMSS353, , True)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectPetrolRequest")
   err.Raise gErrhandler.LastErrNo, "SelectPetrolRequest", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.cStatusBar1.FormNo = mScreenNo
   frmMain.lblScreenName.Caption = TITLE_NAME
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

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

Private Sub SelectPetrolStock()
On Error GoTo ErrHandle
   
   Dim strStock As String
   Dim strStockType As String
   Dim strStockDesc As String
   
   If grdData.row <= 0 Then
      GoTo BEFORE_EXIT
   End If
   
   strStockType = mCArray.data(grdData.RowIndex(grdData.row), CONST_STOCK_TYPE)
   strStock = GetServiceTypeDesc2(strStockType)
   If strStockType = SEVICE_TYPE_CAR_FLAG Then
      strStockDesc = mCArray.data(grdData.RowIndex(grdData.row), CONST_STOCK_DESC)
      If Len(strStockDesc) = gBudgetEquipType.Gov_DOH_NO_Lenght Then
         strStockDesc = FormatMask(strStockDesc, gConstMachineMask8)
      ElseIf Len(strStockDesc) = gBudgetEquipType.NonGov_DOH_NO_Lenght Then
         strStockDesc = FormatMask(strStockDesc, gConstMachineMask9)
      End If
      strStock = strStock & " " & strStockDesc
   End If
   
   frmEMSS352.DocNo = mCArray.data(grdData.RowIndex(grdData.row), CONST_DOC_NO)
   frmEMSS352.DohIdCar = mCArray.data(grdData.RowIndex(grdData.row), CONST_DOH_ID)
   frmEMSS352.DohNo = mCArray(grdData.row, CONST_STOCK_DESC)
   frmEMSS352.ServiceType = mCArray.data(grdData.RowIndex(grdData.row), CONST_STOCK_TYPE)
   frmEMSS352.PetrolControlID = mCArray.data(grdData.RowIndex(grdData.row), CONST_PETROL_CONTROL_ID)
   frmEMSS352.LetYearMonth = mCArray.data(grdData.RowIndex(grdData.row), CONST_YEAR_MONTH)
   frmEMSS352.HeaderCaption = strStock
   
   Call Openform_Child(frmEMSS352, , True)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectPetrolStock")
   err.Raise gErrhandler.LastErrNo, "SelectPetrolStock", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle

   Set mLock = New clsLockUI
   Call mLock.init(Me)

   mScreenNo = SCREENNO(MODULE_NAME) & "-" & gCurrBudgetEquipType
   Me.tag = mScreenNo
   cmdPetrol.tag = "EMSS352-" & gCurrBudgetEquipType
   cmdPetrolStock.tag = "TRANS-PETROL-STOCK"
   cmdRequest.tag = "EMSS353-" & gCurrBudgetEquipType
   

   Call InitForm_Style(Me)
   Call InitGrid
   
   If Not ListPetrolStock Then
      GoTo BEFORE_EXIT
   End If
   
   If mCArray.ItemCount = 0 Then
      cmdPetrol.Enabled = False
      cmdPetrolStock.Enabled = False
      'cmdRequest.Enabled = False
   Else
      cmdPetrol.Enabled = cBoolTag(cmdPetrol.tag)
      cmdPetrolStock.Enabled = cBoolTag(cmdPetrolStock.tag)
      'cmdRequest.Enabled = cbooltag(cmdRequest.tag)
   End If
   
   Call FillData
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
   
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set frmEMSS351 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub InitGrid()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEx = New CGridEX
   Set mCArray = New CGrdArray

   Call Grid_Init_Default(grdData, False, True, False)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยบริการ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ใบรับ-จ่ายน้ำมัน", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ใบสั่งจ่ายน้ำมันที่ยังไม่ได้ตัด", 3, jgexAlignLeft)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "CONST_PETROL_CONTROL_ID", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "CONST_STOCK_TYPE", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "CONST_STOCK_DESC", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "CONST_DOH_ID", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "CONST_DOC_NO", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "CONST_UNCUT_PETROL_REQ", 0, jgexAlignCenter, jgexNoButton, , False)
   
   m_TotalWidth = 7

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = False
   grdData.ColumnAutoResize = True
   
   grdData.AllowEdit = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Public Function ListPetrolStock() As Boolean
On Error GoTo ErrHandle

   Dim i As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim pData() As String
   Dim strStock As String
   Dim strDoh As String
   Dim strDate As String
   
   Dim strLastStock_Doh As String
   Dim strLastYearMonth_DocNo As String
   Dim strLastUncut As String

   ListPetrolStock = False
   
   strServiceName = "E3_LstPetrolStock"
   
   mCArray.Clear
   mCGridEx.Rebind
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_List(gSASc, lngSout, , , False) Then
      GoTo BEFORE_EXIT
   End If
   
   ReDim pData(CONST_COL_COUNT - 1) As String
   mRecordCount = val(gSASc.SASDGetValue(lngSout, "RECORD_COUNT"))

   For i = 1 To mRecordCount

      lngRow = i - 1

      pData(CONST_STOCK_TYPE) = SASDGetValue_Array(gSASc, lngSout, "STOCK_TYPE", lngRow)
      pData(CONST_STOCK_DESC) = SASDGetValue_Array(gSASc, lngSout, "STOCK_DESC", lngRow)
      pData(CONST_DOH_ID) = SASDGetValue_Array(gSASc, lngSout, "DOH_ID", lngRow)
      pData(CONST_PETROL_CONTROL_ID) = SASDGetValue_Array(gSASc, lngSout, "PETROL_CONTROL_ID", lngRow)
      pData(CONST_YEAR_MONTH) = SASDGetValue_Array(gSASc, lngSout, "YEAR_MONTH", lngRow)
      
      pData(CONST_DOC_NO) = SASDGetValue_Array(gSASc, lngSout, "DOC_NO", lngRow)
      pData(CONST_UNCUT_PETROL_REQ) = SASDGetValue_Array(gSASc, lngSout, "UNCUT_PETROL_REQ", lngRow)
      If strLastUncut = pData(CONST_UNCUT_PETROL_REQ) Then
         pData(CONST_UNCUT_PETROL_REQ_SHOW) = ""
      Else
         pData(CONST_UNCUT_PETROL_REQ_SHOW) = pData(CONST_UNCUT_PETROL_REQ)
      End If
      strLastUncut = pData(CONST_UNCUT_PETROL_REQ)
      
      strStock = GetServiceTypeDesc2(pData(CONST_STOCK_TYPE))
      If pData(CONST_STOCK_TYPE) = SEVICE_TYPE_CAR_FLAG Then
         strDoh = pData(CONST_STOCK_DESC)
         If Len(strDoh) = gBudgetEquipType.Gov_DOH_NO_Lenght Then
            strDoh = FormatMask(strDoh, gConstMachineMask8)
         Else
            strDoh = FormatMask(strDoh, gConstMachineMask9)
         End If
      ElseIf pData(CONST_STOCK_TYPE) = SEVICE_TYPE_CENTER_FLAG Then
         strDoh = pData(CONST_STOCK_DESC)
      End If
      
      pData(CONST_STOCK) = strStock & " " & strDoh
      If strLastStock_Doh = pData(CONST_STOCK) Then
         pData(CONST_STOCK) = ""
      Else
         strLastStock_Doh = pData(CONST_STOCK)
      End If
      pData(CONST_YEAR_MONTH_DOC_NO) = YearMonth(pData(CONST_YEAR_MONTH), True) & " - " & pData(CONST_DOC_NO)
      If strLastYearMonth_DocNo = pData(CONST_YEAR_MONTH_DOC_NO) Then
         pData(CONST_YEAR_MONTH_DOC_NO) = ""
      Else
         strLastYearMonth_DocNo = pData(CONST_YEAR_MONTH_DOC_NO)
      End If
      
      If Not mCArray.Add(pData) Then
         GoTo BEFORE_EXIT
      End If

   Next i

   mCGridEx.Rebind
   grdData.ColumnAutoResize = True
   
   ListPetrolStock = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ListPetrolStock")
   err.Raise gErrhandler.LastErrNo, "ListPetrolStock", gErrhandler.LastErrMsg
End Function

Private Function YearMonth_2_ShortThaiDate(pYearMonth) As String
On Error GoTo ErrHandle

   Dim strDate As String

   YearMonth_2_ShortThaiDate = ""
   
   strDate = pYearMonth
   
   YearMonth_2_ShortThaiDate = strDate

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "YearMonth_2_ShortThaiDate")
   err.Raise gErrhandler.LastErrNo, "YearMonth_2_ShortThaiDate", gErrhandler.LastErrMsg
End Function

Private Sub grdData_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle

   Call FillData

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Public Sub FillData()
On Error GoTo ErrHandle

   Dim strID As String
   Dim strServiceType As String
   Dim strUnCut As String
   Dim strDocNo As String
   
   strID = mCArray.data(grdData.RowIndex(grdData.row), CONST_PETROL_CONTROL_ID)
   strServiceType = mCArray.data(grdData.RowIndex(grdData.row), CONST_STOCK_TYPE)
   strDocNo = mCArray.data(grdData.RowIndex(grdData.row), CONST_DOC_NO)
   
   If Len(strID) > 0 Then
      cmdRequest.Enabled = cBoolTag(cmdRequest.tag)
      cmdPetrol.Caption = "แสดงรายละเอียดใบรับ-จ่ายน้ำมัน"
      
      If strServiceType = SEVICE_TYPE_CAR_FLAG Then
         cmdPetrolStock.Enabled = cBoolTag(cmdPetrolStock.tag)
         If Len(strDocNo) > 0 Then
            cmdPetrolStock.Caption = "โอนใบรับ-จ่ายน้ำมัน เลขที่ " & strDocNo
         End If
      Else
         cmdPetrolStock.Enabled = False
         cmdPetrolStock.Caption = "โอนใบรับ-จ่ายน้ำมัน"
      End If
      
   Else
      cmdRequest.Enabled = False
      cmdPetrol.Caption = "เพิ่มรายละเอียดใบรับ-จ่ายน้ำมัน"
      cmdPetrolStock.Enabled = False
      cmdPetrolStock.Caption = "โอนใบรับ-จ่ายน้ำมัน"
   End If
   
   strUnCut = mCArray.data(grdData.RowIndex(grdData.row), CONST_UNCUT_PETROL_REQ)
   If Len(strUnCut) > 0 Then
      cmdRequest.Caption = "แสดงรายละเอียดใบสั่ง-จ่ายน้ำมัน"
   Else
      cmdRequest.Caption = "เพิ่มรายละเอียดใบสั่ง-จ่ายน้ำมัน"
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData")
   err.Raise gErrhandler.LastErrNo, "FillData", gErrhandler.LastErrMsg
End Sub
