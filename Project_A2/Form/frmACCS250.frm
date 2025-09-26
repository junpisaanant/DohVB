VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS250 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ข้อมูลใบเสร็จ [ACCS250]"
   ClientHeight    =   5940
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   8700
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5940
   ScaleWidth      =   8700
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   5925
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   8730
      Begin VB.CommandButton cmdExit 
         Caption         =   "ปิด"
         Height          =   375
         Left            =   7275
         TabIndex        =   2
         Top             =   5430
         Width           =   1335
      End
      Begin VB.CommandButton cmdSelect 
         Caption         =   "เลือก"
         Height          =   375
         Left            =   90
         TabIndex        =   1
         Top             =   5430
         Width           =   1335
      End
      Begin GridEX20.GridEX grdData 
         Height          =   5265
         Left            =   90
         TabIndex        =   3
         Top             =   120
         Width           =   8520
         _ExtentX        =   15028
         _ExtentY        =   9287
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
         FormatStyle(1)  =   "frmACCS250.frx":0000
         FormatStyle(2)  =   "frmACCS250.frx":015C
         FormatStyle(3)  =   "frmACCS250.frx":020C
         FormatStyle(4)  =   "frmACCS250.frx":02C0
         FormatStyle(5)  =   "frmACCS250.frx":0398
         FormatStyle(6)  =   "frmACCS250.frx":0450
         FormatStyle(7)  =   "frmACCS250.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS250.frx":0550
      End
   End
End
Attribute VB_Name = "frmACCS250"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmACCS250"
Private Const SCREEN_ID = "ACCS250"
Private Const TITLE_NAME = "ข้อมูลใบเสร็จ / ใบลดหนี้ค่าเช่า"

Private Const ORG_TASK_M As String = "งานบำรุง"
Private Const ORG_TASK_OTHER As String = "งานก่อสร้าง"
Private Const ORG_TASK_M_CODE As String = "M"

Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private mLock As ClsLockUI

Private mOrgID As String
Private mBudgetYear As String
Private mRevenueTypeId As String
Private mSelectedArray As CgrdArray
Private mRenterID As String
Private mMappingType As String
Private mRentYYYYMM As String

Private Const MAPPING_RCP As String = "I"
Private Const MAPPING_CN As String = "R"

Private m_CANCEL As Boolean

Private Enum COL
   C_CHECK
   C_RCP_DATE
   C_RCP_NO
   C_RCP_RENT_YM
   C_TREASURY_RCP_DATE
   C_RCP_AMT
   C_MAP_W_AMT
   C_MAP_C_AMT
   C_MAP_V_AMT
   C_MAP_O_AMT
   C_MAP_S_AMT
   C_MAP_VAT_AMT
   C_TOT_MAP_AMT
   C_RCP_ID
   C_ORG_TASK
   C_COUNT
End Enum

Private Enum COL_CN
   C_CHECK
   C_DCC_DOC_NO
   C_DOC_NO
   C_DOC_DATE
   C_RB_DOC_NO
   C_CN_AMT
   C_CN_MAP_W
   C_CN_MAP_C
   C_CN_MAP_V
   C_CN_MAP_O
   C_CN_MAP_S
   C_CN_MAP_VAT
   C_CN_TOT_MAP
   C_DCC_ID
   C_RB_WD_ID
   C_COUNT
End Enum

Public Property Let P_ORG_ID(pValue As String)
   mOrgID = pValue
End Property

Public Property Let P_BUDGET_YEAR(pValue As String)
   mBudgetYear = pValue
End Property

Public Property Let P_REVENUE_TYPE_ID(pValue As String)
   mRevenueTypeId = pValue
End Property

Public Property Let P_RENTER_ID(pValue As String)
   mRenterID = pValue
End Property

Public Property Let P_MAPPING_TYPE(pValue As String)
   mMappingType = pValue
End Property

Public Property Let P_SELECTED_ARRAY(pValue As CgrdArray)
   Call CloneCGridArray(pValue, mSelectedArray)
End Property

Public Property Let P_RENT_YYYY_MM(pValue As String)
   mRentYYYYMM = pValue
End Property

'************* OUTPUT *************

Public Property Get P_SELECT_CANCEL() As Boolean
   P_SELECT_CANCEL = m_CANCEL
End Property

Public Property Get P_RCP_DATA() As CgrdArray
   Call CloneCGridArray(mCArray, P_RCP_DATA)
End Property

'================================= Sub Program =================================

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle

   Dim Index As Integer
   
   Index = 0
   grdData.TabIndex = Index
   Index = Index + 1
   cmdSelect.TabIndex = Index
   Index = Index + 1
   cmdExit.TabIndex = Index
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub initData()
On Error GoTo ErrHandle

   Call InitForm_Style(Me, True, True, True)
   
   If mMappingType = MAPPING_RCP Then
      Me.Caption = "ข้อมูลใบเสร็จรับเงิน" & Space(1) & "[" & SCREEN_ID & "]"
   Else
      Me.Caption = "ข้อมูลใบลดหนี้ค่าเช่า / เงินค่าเช่าที่จ่ายเกิน" & Space(1) & "[" & SCREEN_ID & "]"
   End If

   m_CANCEL = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initData")
   err.Raise gErrhandler.LastErrNo, "initData", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "", 1, jgexAlignCenter)
   
   If mMappingType = MAPPING_CN Then
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ใบลดหนี้ค่าเช่าเลขที่", 5, jgexAlignCenter)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่หนังสือ", 6, jgexAlignLeft)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลงวันที่", 4, jgexAlignCenter)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จ่ายเกินจากใบแจ้งหนี้ / เพิ่มหนี้เลขที่", 7, jgexAlignCenter)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินลดหนี้ / จ่ายเกิน", 5, jgexAlignRight)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ Map รหัส W", 0, jgexAlignRight, , , False)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ Map รหัส C", 0, jgexAlignRight, , , False)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ Map รหัส V", 0, jgexAlignRight, , , False)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ Map รหัส O", 0, jgexAlignRight, , , False)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ Map รหัส S", 0, jgexAlignRight, , , False)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ Map  VAT", 0, jgexAlignRight, , , False)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รวมชำระ", 0, jgexAlignRight, , , False)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสอ้างอิงใบลดหนี้ค่าเช่า", 0, jgexAlignRight, , , False)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสอ้างอิงรายได้รอถอนคืน", 0, jgexAlignCenter, , , False)
      Call mCArray.Init(COL_CN.C_COUNT)
     
   Else
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ใบเสร็จรับเงิน", 5, jgexAlignCenter)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบเสร็จรับเงิน", 5, jgexAlignCenter)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่าเดือน / ปี", 3, jgexAlignCenter)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เงินเข้าคลัง", 0, jgexAlignCenter, , , False)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินคงเหลือที่สามารถ Map ได้", 7, jgexAlignRight)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ Map รหัส W", 0, jgexAlignRight, , , False)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ Map รหัส C", 0, jgexAlignRight, , , False)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ Map รหัส V", 0, jgexAlignRight, , , False)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ Map รหัส O", 0, jgexAlignRight, , , False)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ Map รหัส S", 0, jgexAlignRight, , , False)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ Map  VAT", 0, jgexAlignRight, , , False)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รวมชำระ", 0, jgexAlignRight, , , False)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสอ้างอิงใบเสร็จ", 0, jgexAlignRight, , , False)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสประเภทงาน", 0, jgexAlignCenter, , , False)
      
      Call mCArray.Init(COL.C_COUNT)
   End If
   
   m_TotalWidth = 20
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
         
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   grdData.AllowEdit = True

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub


Private Function LoadData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim pdata() As String
   Dim i As Long
   Dim j As Long
   Dim cls As clsPipeData
   Dim lngMinusColCheck As Integer
      
   LoadData = False

   mCArray.Clear
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mOrgID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REVENUE_TYPE_ID", mRevenueTypeId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENTER_ID", mRenterID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "MAPPING_TYPE", mMappingType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_YYYY_MM", mRentYYYYMM) Then GoTo BEFORE_EXIT
                  
   If Not modUtil.CallService(gSaSc, "A2_LstReceiptForMap", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT

   lngMinusColCheck = 1
   
   Set cls = New clsPipeData
   
   If mMappingType = MAPPING_RCP Then
      RowCount = val(SASDGetValue(gSaSc, rcode, row_count))
      ReDim pdata(COL.C_COUNT) As String
      
      If Not cls.Init(gSaSc, ColumnPipe, RowCount, COL.C_COUNT, rcode) Then
         GoTo BEFORE_EXIT
      End If
      
      Call cls.SetValue(COL.C_RCP_DATE, "RCP_DATE")
      Call cls.SetValue(COL.C_RCP_NO, "RCP_NO")
      Call cls.SetValue(COL.C_RCP_RENT_YM, "RCP_RENT_YM")
      Call cls.SetValue(COL.C_TREASURY_RCP_DATE, "TREASURY_RCP_DATE")
      Call cls.SetValue(COL.C_RCP_AMT, "RCP_AMT")
      Call cls.SetValue(COL.C_MAP_W_AMT, "MAP_W_AMT")
      Call cls.SetValue(COL.C_MAP_C_AMT, "MAP_C_AMT")
      Call cls.SetValue(COL.C_MAP_V_AMT, "MAP_V_AMT")
      Call cls.SetValue(COL.C_MAP_O_AMT, "MAP_O_AMT")
      Call cls.SetValue(COL.C_MAP_S_AMT, "MAP_S_AMT")
      Call cls.SetValue(COL.C_MAP_VAT_AMT, "MAP_VAT_AMT")
      Call cls.SetValue(COL.C_TOT_MAP_AMT, "TOT_MAP_AMT")
      Call cls.SetValue(COL.C_RCP_ID, "RCP_ID")
      Call cls.SetValue(COL.C_ORG_TASK, "ORG_TASK")
      
      For i = 0 To RowCount - 1
         pdata(COL.C_CHECK) = vbUnchecked
         pdata(COL.C_RCP_DATE) = ThaiDate(cls.GetValue(COL.C_RCP_DATE))
         pdata(COL.C_RCP_NO) = cls.GetValue(COL.C_RCP_NO)
         pdata(COL.C_RCP_RENT_YM) = cls.GetValue(COL.C_RCP_RENT_YM)
         pdata(COL.C_TREASURY_RCP_DATE) = ThaiDate(cls.GetValue(COL.C_TREASURY_RCP_DATE))
         pdata(COL.C_RCP_AMT) = Format_Money(cls.GetValue(COL.C_RCP_AMT))
         pdata(COL.C_MAP_W_AMT) = Format_Money(cls.GetValue(COL.C_MAP_W_AMT))
         pdata(COL.C_MAP_C_AMT) = Format_Money(cls.GetValue(COL.C_MAP_C_AMT))
         pdata(COL.C_MAP_V_AMT) = Format_Money(cls.GetValue(COL.C_MAP_V_AMT))
         pdata(COL.C_MAP_O_AMT) = Format_Money(cls.GetValue(COL.C_MAP_O_AMT))
         pdata(COL.C_MAP_S_AMT) = Format_Money(cls.GetValue(COL.C_MAP_S_AMT))
         pdata(COL.C_MAP_VAT_AMT) = Format_Money(cls.GetValue(COL.C_MAP_VAT_AMT))
         pdata(COL.C_TOT_MAP_AMT) = Format_Money(cls.GetValue(COL.C_TOT_MAP_AMT))
         pdata(COL.C_RCP_ID) = cls.GetValue(COL.C_RCP_ID)
         pdata(COL.C_ORG_TASK) = cls.GetValue(COL.C_ORG_TASK)
         
         For j = 1 To mSelectedArray.ItemCount
            If pdata(COL.C_RCP_NO) = mSelectedArray(j, COL.C_RCP_NO - lngMinusColCheck) Then
               GoTo NEXT_LOOP
            End If
         Next j
         mCArray.Add pdata
NEXT_LOOP:
      Next i

   Else
      RowCount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT_2))
      ReDim pdata(COL_CN.C_COUNT) As String
      
      If Not cls.Init(gSaSc, ColumnPipe, RowCount, COL_CN.C_COUNT, rcode) Then
         GoTo BEFORE_EXIT
      End If
      
      Call cls.SetValue(COL_CN.C_DCC_DOC_NO, "DCC_DOC_NO")
      Call cls.SetValue(COL_CN.C_DOC_NO, "DOC_NO")
      Call cls.SetValue(COL_CN.C_DOC_DATE, "DOC_DATE")
      Call cls.SetValue(COL_CN.C_RB_DOC_NO, "RB_DOC_NO")
      Call cls.SetValue(COL_CN.C_CN_AMT, "CN_AMT")
      Call cls.SetValue(COL_CN.C_CN_MAP_W, "CN_MAP_W")
      Call cls.SetValue(COL_CN.C_CN_MAP_C, "CN_MAP_C")
      Call cls.SetValue(COL_CN.C_CN_MAP_V, "CN_MAP_V")
      Call cls.SetValue(COL_CN.C_CN_MAP_O, "CN_MAP_O")
      Call cls.SetValue(COL_CN.C_CN_MAP_S, "CN_MAP_S")
      Call cls.SetValue(COL_CN.C_CN_MAP_VAT, "CN_MAP_VAT")
      Call cls.SetValue(COL_CN.C_CN_TOT_MAP, "CN_TOT_MAP")
      Call cls.SetValue(COL_CN.C_DCC_ID, "DCC_ID")
      Call cls.SetValue(COL_CN.C_RB_WD_ID, "RB_WD_ID")
                  
      For i = 0 To RowCount - 1
         pdata(COL_CN.C_CHECK) = vbUnchecked
         pdata(COL_CN.C_DCC_DOC_NO) = cls.GetValue(COL_CN.C_DCC_DOC_NO)
         pdata(COL_CN.C_DOC_NO) = cls.GetValue(COL_CN.C_DOC_NO)
         pdata(COL_CN.C_DOC_DATE) = ThaiDate(cls.GetValue(COL_CN.C_DOC_DATE))
         pdata(COL_CN.C_RB_DOC_NO) = cls.GetValue(COL_CN.C_RB_DOC_NO)
         pdata(COL_CN.C_CN_AMT) = Format_Money(cls.GetValue(COL_CN.C_CN_AMT))
         pdata(COL_CN.C_CN_MAP_W) = Format_Money(cls.GetValue(COL_CN.C_CN_MAP_W))
         pdata(COL_CN.C_CN_MAP_C) = Format_Money(cls.GetValue(COL_CN.C_CN_MAP_C))
         pdata(COL_CN.C_CN_MAP_V) = Format_Money(cls.GetValue(COL_CN.C_CN_MAP_V))
         pdata(COL_CN.C_CN_MAP_O) = Format_Money(cls.GetValue(COL_CN.C_CN_MAP_O))
         pdata(COL_CN.C_CN_MAP_S) = Format_Money(cls.GetValue(COL_CN.C_CN_MAP_S))
         pdata(COL_CN.C_CN_MAP_VAT) = Format_Money(cls.GetValue(COL_CN.C_CN_MAP_VAT))
         pdata(COL_CN.C_CN_TOT_MAP) = Format_Money(cls.GetValue(COL_CN.C_CN_TOT_MAP))
         pdata(COL_CN.C_DCC_ID) = cls.GetValue(COL_CN.C_DCC_ID)
         pdata(COL_CN.C_RB_WD_ID) = cls.GetValue(COL_CN.C_RB_WD_ID)
                  
         For j = 1 To mSelectedArray.ItemCount
            If pdata(COL_CN.C_RB_WD_ID) = mSelectedArray(j, COL_CN.C_RB_WD_ID - lngMinusColCheck) Then
               GoTo NEXT_LOOP2
            End If
         Next j
         mCArray.Add pdata
NEXT_LOOP2:
      Next i

   End If
   
   LoadData = True

BEFORE_EXIT:
   mCGridEx.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle

   m_CANCEL = False
   Call DoExit
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSelect_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'==================================== Event ====================================

Private Sub Form_Load()
On Error GoTo ErrHandle
   
   Set mLock = New ClsLockUI
   Call mLock.Init(Me)
   
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call initGrid
   Call SetTabIndex
   Call initData

   Call CenterForm(Me)
   If Not LoadData Then
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   cmdSelect.Enabled = False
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

'==================================== Button ====================================

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   m_CANCEL = True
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

Private Sub grdData_Click()
On Error GoTo ErrHandle

   Dim i As Long
   
   If grdData.COL <> COL.C_CHECK + 1 Then GoTo BEFORE_EXIT
   If Not grdData.row > 0 Then GoTo BEFORE_EXIT
   
   Call mCGridEx.RefreshRowIndex(grdData.row)
   
   If val(grdData.value(COL.C_CHECK + 1)) <> 0 Then
      mCArray(grdData.row, COL.C_CHECK) = CHK_TRUE
   Else
      mCArray(grdData.row, COL.C_CHECK) = CHK_FALSE
   End If
   
   For i = 1 To mCArray.ItemCount
      If mCArray(i, COL.C_CHECK) = vbChecked Then
         cmdSelect.Enabled = True
         GoTo BEFORE_EXIT
      End If
   Next i
   
   cmdSelect.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
