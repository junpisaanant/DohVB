VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS102_2 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   5370
   ClientLeft      =   105
   ClientTop       =   675
   ClientWidth     =   10335
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5370
   ScaleWidth      =   10335
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   90
      TabIndex        =   1
      Top             =   4920
      Width           =   1230
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   9045
      TabIndex        =   2
      Top             =   4920
      Width           =   1230
   End
   Begin GridEX20.GridEX GridCon_Detail 
      Height          =   4815
      Left            =   90
      TabIndex        =   0
      Top             =   60
      Width           =   10155
      _ExtentX        =   17912
      _ExtentY        =   8493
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
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   5
      Column(1)       =   "frmEMSS102_2.frx":0000
      Column(2)       =   "frmEMSS102_2.frx":0160
      Column(3)       =   "frmEMSS102_2.frx":02A8
      Column(4)       =   "frmEMSS102_2.frx":03F4
      Column(5)       =   "frmEMSS102_2.frx":0514
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS102_2.frx":0650
      FormatStyle(2)  =   "frmEMSS102_2.frx":07AC
      FormatStyle(3)  =   "frmEMSS102_2.frx":085C
      FormatStyle(4)  =   "frmEMSS102_2.frx":0910
      FormatStyle(5)  =   "frmEMSS102_2.frx":09E8
      FormatStyle(6)  =   "frmEMSS102_2.frx":0AA0
      ImageCount      =   0
      PrinterProperties=   "frmEMSS102_2.frx":0B80
   End
End
Attribute VB_Name = "frmEMSS102_2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS102_2"
Private Const SCREEN_ID = "EMSS102_2"
Private Const TITLE_NAME = "ข้อมูลสัญญา / การบริจาค"
Private mGridEX As CGridEX
Private mArray As CgrdArray
Private tmpArray As CgrdArray
Private BUDGET_EQUIP_TYPE As String

Private Const CONST_EQ_CON_NO = 0
Private Const CONST_RECEIPT_DATE = 1
Private Const CONST_EQ_TYPE_NAME = 2
Private Const CONST_MAKE_NAME = 3
Private Const CONST_MODEL_NAME = 4
Private Const CONST_QUANTITY = 5
Private Const CONST_EQ_CON_ID = 6
Private Const CONST_COL_COUNT = 7

Private m_Cancel As Boolean
Private mConIndex As String
Private mBUDGET_EQUIP_TYPE As String

Public Property Set setMArray(value As CgrdArray)
   Set tmpArray = value
End Property


Public Property Get SelectCancel() As Boolean
On Error GoTo ErrHandle
   
   SelectCancel = m_Cancel

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_SelectCancel")
   Err.Raise gErrhandler.LastErrNo, "PropGet_SelectCancel", gErrhandler.LastErrMsg
End Property

Public Property Get ConIndex() As String
On Error GoTo ErrHandle
   
   ConIndex = mConIndex

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_gCONID")
   Err.Raise gErrhandler.LastErrNo, "PropGet_gCONID", gErrhandler.LastErrMsg
End Property

Public Property Get gBUDGET_EQUIP_TYPE() As String
On Error GoTo ErrHandle
   
   gBUDGET_EQUIP_TYPE = mBUDGET_EQUIP_TYPE

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_gBUDGET_EQUIP_TYPE")
   Err.Raise gErrhandler.LastErrNo, "PropGet_gBUDGET_EQUIP_TYPE", gErrhandler.LastErrMsg
End Property

Public Property Let gBUDGET_EQUIP_TYPE(ByVal pData As String)
On Error GoTo ErrHandle
   
   mBUDGET_EQUIP_TYPE = pData

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_gBUDGET_EQUIP_TYPE")
   Err.Raise gErrhandler.LastErrNo, "PropLet_gBUDGET_EQUIP_TYPE", gErrhandler.LastErrMsg
End Property


Private Sub cmdChoose_Click()
On Error GoTo ErrHandle


   If Not MyChooseClick Then GoTo BEFORE_EXIT
'   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdChoose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub cmdClose_Click()
On Error GoTo ErrHandle
   
   m_Cancel = True
   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClose_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdClose_Click", gErrhandler.LastErrMsg
End Sub



Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call InitForm_Style(Me, True, True, True)

   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   Set mGridEX = New CGridEX
   Set mArray = New CgrdArray
   mBUDGET_EQUIP_TYPE = ""
   Call initGrid
   cmdChoose.enabled = False
   If Not LoadData Then GoTo BEFORE_EXIT
   cmdChoose.enabled = True
   m_Cancel = True
   BUDGET_EQUIP_TYPE = gSelectBudget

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
   Set mLock = Nothing
   Set mGridEX = Nothing
   Set mArray = Nothing
   Set frmEMSS127 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Sub GridCon_Detail_DblClick()
On Error GoTo ErrHandle


   If Not MyChooseClick Then GoTo BEFORE_EXIT


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridCon_Detail_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Call Grid_Init_Default(GridCon_Detail, False, True, False)

'Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่สัญญา", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ตรวจรับ", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสเครื่องจักรกล", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยี่ห้อเครื่องจักรกล", 2, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รุ่นเครื่องจักรกล", 2, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน", 1, jgexAlignRight)

m_TotalWidth = 12
Call CrateGrid(GridCon_Detail, m_GXColumns, m_TotalWidth)
Call mArray.init(CONST_COL_COUNT)
Call mGridEX.InitObject(GridCon_Detail, mArray, , True)

GridCon_Detail.Columns(CONST_EQ_CON_NO + 1).Width = 2400
   
''mGridEX.ColumnFormat(CONST_EQ_CON_ID + 1) = cfNone
'mGridEX.ColumnFormat(CONST_EQ_CON_NO + 1) = cfNone
'mGridEX.ColumnFormat(CONST_RECEIPT_DATE + 1) = cfNone
'mGridEX.ColumnFormat(CONST_EQ_TYPE_NAME + 1) = cfNone
'mGridEX.ColumnFormat(CONST_MAKE_NAME + 1) = cfNone
'mGridEX.ColumnFormat(CONST_MODEL_NAME + 1) = cfNone
'mGridEX.ColumnFormat(CONST_QUANTITY + 1) = cfNone

'mGridEX.AutoSortColumn = False
mGridEX.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function MyChooseClick() As Boolean
On Error GoTo ErrHandle

   MyChooseClick = False
   
   If mArray.ItemCount <> 0 Then
      mConIndex = GridCon_Detail.row
      m_Cancel = False
      Me.Hide
   End If

   MyChooseClick = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyChooseClick")
   Err.Raise gErrhandler.LastErrNo, "MyChooseClick", gErrhandler.LastErrMsg
End Function

Private Sub GridCon_Detail_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle


   If KeyCode = 13 Then
      If Not MyChooseClick Then GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridCon_Detail_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim pData() As String
Dim sCon_no As String, sCon_no_like As String
Dim sDateFrom As String
Dim sDateTo As String
Dim i As Long

   LoadData = False

   ReDim pData(CONST_COL_COUNT - 1) As String

'   Set MArray = TmpArray
   
   
   For i = 1 To tmpArray.ItemCount
      pData(CONST_EQ_CON_NO) = tmpArray.data(i, CONST_EQ_CON_NO)
      pData(CONST_RECEIPT_DATE) = ThaiDate(tmpArray.data(i, CONST_RECEIPT_DATE))
      pData(CONST_EQ_TYPE_NAME) = tmpArray.data(i, CONST_EQ_TYPE_NAME)
      pData(CONST_MAKE_NAME) = tmpArray.data(i, CONST_MAKE_NAME)
      pData(CONST_MODEL_NAME) = tmpArray.data(i, CONST_MODEL_NAME)
      pData(CONST_QUANTITY) = Format_Number(tmpArray.data(i, CONST_QUANTITY), 0)
      pData(CONST_EQ_CON_ID) = tmpArray.data(i, CONST_EQ_CON_ID)
      mArray.Add pData
   Next i
   
   mGridEX.Rebind
   
   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

      mArray.Clear
      mGridEX.Rebind
      cmdChoose.enabled = False
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtCon_no_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

      mArray.Clear
      mGridEX.Rebind
      cmdChoose.enabled = False
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtCon_no_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
