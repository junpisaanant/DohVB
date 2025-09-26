VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS201d 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "ข้อมูลเอกสารอ้างอิงการนำส่งเงินค่าเช่าเครื่องจักรกล [frmACCS201d]"
   ClientHeight    =   4575
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   9225
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4575
   ScaleWidth      =   9225
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   7980
      TabIndex        =   0
      Top             =   4110
      Width           =   1215
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4020
      Left            =   30
      TabIndex        =   1
      Top             =   30
      Width           =   9135
      _ExtentX        =   16113
      _ExtentY        =   7091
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
      FormatStyle(1)  =   "frmACCS201d.frx":0000
      FormatStyle(2)  =   "frmACCS201d.frx":015C
      FormatStyle(3)  =   "frmACCS201d.frx":020C
      FormatStyle(4)  =   "frmACCS201d.frx":02C0
      FormatStyle(5)  =   "frmACCS201d.frx":0398
      FormatStyle(6)  =   "frmACCS201d.frx":0450
      FormatStyle(7)  =   "frmACCS201d.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmACCS201d.frx":0550
   End
End
Attribute VB_Name = "frmACCS201d"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmACCS201d"
Private Const SCREEN_ID = "ACCS201d"
Private Const TITLE_NAME = "ข้อมูลเอกสารอ้างอิงการนำส่งเงินค่าเช่าเครื่องจักรกล"

Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private mLock As ClsLockUI
Private m_CANCEL As Boolean
Private mSendTreasuryId As String
Private mOrgId As String
Private mBudgetYear As String

Private Enum COL
   C_RCP_DATE
   C_YYYY_MM
   C_RCP_NO
   C_RENTER_NAME
   C_INV_DCC_NO
   C_SK_DCC_NO
   C_SK_DCC_DATE
   C_RCP_AMT
   C_MAP_AMT
   C_COUNT
End Enum

Public Property Let SendTreasuryId(sVal As String)
   mSendTreasuryId = sVal
End Property

Public Property Let OrgId(sVal As String)
   mOrgId = sVal
End Property

Public Property Let BudgetYear(sVal As String)
   mBudgetYear = sVal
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

Private Sub initGrid()
On Error GoTo ErrHandle
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ใบเสร็จรับเงิน", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประจำเดือนการใช้งาน", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบเสร็จรับเงิน", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้เช่า", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อ้างอิงใบแจ้งหนี้ / เพิ่มหนี้เลขที่", 7, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่หนังสือ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่หนังสือ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินตามใบเสร็จ", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่มีการ Map", 4, jgexAlignRight)
         
   m_TotalWidth = 20
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   
   Call mCArray.Init(COL.C_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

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
   Dim pData(COL.C_COUNT) As String
   Dim i As Long
   Dim cls As clsPipeData
   
   LoadData = False

   mCArray.Clear
     
      pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SEND_TREASURY_ID", mSendTreasuryId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mOrgId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, "A2_LstSendRefDoc", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   RowCount = val(SASDGetValue(gSaSc, rcode, row_count))
   Set cls = New clsPipeData

   Call cls.Init(gSaSc, ColumnPipe, RowCount, COL.C_COUNT, rcode)
   Call cls.SetValue(COL.C_RCP_DATE, "RCP_DATE")
   Call cls.SetValue(COL.C_YYYY_MM, "YYYY_MM")
   Call cls.SetValue(COL.C_RCP_NO, "RCP_NO")
   Call cls.SetValue(COL.C_RENTER_NAME, "RENTER_NAME")
   Call cls.SetValue(COL.C_INV_DCC_NO, "INV_DOC_NO")
   Call cls.SetValue(COL.C_SK_DCC_NO, "SK_DOC_NO")
   Call cls.SetValue(COL.C_SK_DCC_DATE, "SK_DOC_DATE")
   Call cls.SetValue(COL.C_RCP_AMT, "RCP_AMT")
   Call cls.SetValue(COL.C_MAP_AMT, "MAP_AMT")
   
   For i = 0 To RowCount - 1
      pData(COL.C_RCP_DATE) = ThaiDate(cls.GetValue(COL.C_RCP_DATE))
      pData(COL.C_YYYY_MM) = cls.GetValue(COL.C_YYYY_MM)
      pData(COL.C_RCP_NO) = cls.GetValue(COL.C_RCP_NO)
      pData(COL.C_RENTER_NAME) = cls.GetValue(COL.C_RENTER_NAME)
      pData(COL.C_INV_DCC_NO) = cls.GetValue(COL.C_INV_DCC_NO)
      pData(COL.C_SK_DCC_NO) = cls.GetValue(COL.C_SK_DCC_NO)
      pData(COL.C_SK_DCC_DATE) = ThaiDate(cls.GetValue(COL.C_SK_DCC_DATE))
      pData(COL.C_RCP_AMT) = Format_Money(cls.GetValue(COL.C_RCP_AMT))
      pData(COL.C_MAP_AMT) = Format_Money(cls.GetValue(COL.C_MAP_AMT))
      mCArray.Add pData
   Next i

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

'==================================== Event ====================================
Private Sub Form_Load()
On Error GoTo ErrHandle

   Set mLock = New ClsLockUI
   Call mLock.Init(Me)

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Me.tag = SCREEN_ID
   Me.Caption = TITLE_NAME & " [" & (SCREEN_ID) & "]"

   Call InitForm_Style(Me, blnSetGrid:=True)
   Call initGrid
   Call CenterForm(Me)
   Call LoadData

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


