VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS199 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   5505
   ClientLeft      =   105
   ClientTop       =   675
   ClientWidth     =   10755
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5505
   ScaleMode       =   0  'User
   ScaleWidth      =   12960.23
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   9480
      TabIndex        =   2
      Top             =   5040
      Width           =   1230
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   120
      TabIndex        =   1
      Top             =   5040
      Visible         =   0   'False
      Width           =   1230
   End
   Begin GridEX20.GridEX GridCon_Detail 
      Height          =   4815
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   10455
      _ExtentX        =   18441
      _ExtentY        =   8493
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      ScrollToolTipColumn=   ""
      HideSelection   =   2
      HeaderStyle     =   3
      AllowEdit       =   0   'False
      BorderStyle     =   2
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "frmEMSS199.frx":0000
      Column(2)       =   "frmEMSS199.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS199.frx":016C
      FormatStyle(2)  =   "frmEMSS199.frx":02C8
      FormatStyle(3)  =   "frmEMSS199.frx":0378
      FormatStyle(4)  =   "frmEMSS199.frx":042C
      FormatStyle(5)  =   "frmEMSS199.frx":0504
      FormatStyle(6)  =   "frmEMSS199.frx":05BC
      ImageCount      =   0
      PrinterProperties=   "frmEMSS199.frx":069C
   End
End
Attribute VB_Name = "frmEMSS199"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS199"
Private Const SCREEN_ID = "EMSS199"
Private Const TITLE_NAME = "ข้อมูล พ.1-28/1 "
Private mGridEX As CGridEX
Private mArray As CgrdArray


Private Const CONST_COL_COUNT = 8
Private Const CONST_F1281_D_ID = 0
Private Const CONST_EQ_CON_NO = 1
Private Const CONST_DOC_DATE = 2
Private Const CONST_RECEIPT_DATE = 3
Private Const CONST_RECEIPT_ORDER = 4
Private Const CONST_EQ_TYPE_NAME = 5
Private Const CONST_EQ_MAKE_NAME = 6
Private Const CONST_EQ_MODEL_NAME = 7
   
Private m_Cancel As Boolean
Private mCon_id As String
Private mCon_no As String

Private mF1281DId As String
Private mBUDGET_EQUIP_TYPE As String
Private mORG_ID As String
Private mORG_CENTER As String


Private mFromLoad As Boolean

Public Property Get SelectCancel() As Boolean
On Error GoTo ErrHandle
   
   SelectCancel = m_Cancel

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_SelectCancel")
   Err.Raise gErrhandler.LastErrNo, "PropGet_SelectCancel", gErrhandler.LastErrMsg
End Property
Public Property Get gCONNO() As String
On Error GoTo ErrHandle
gCONNO = mCon_no
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_gCONNO")
   Err.Raise gErrhandler.LastErrNo, "PropGet_gCONNO", gErrhandler.LastErrMsg
End Property
Public Property Get gCONID() As String
On Error GoTo ErrHandle
   
   gCONID = mCon_id

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_gCONID")
   Err.Raise gErrhandler.LastErrNo, "PropGet_gCONID", gErrhandler.LastErrMsg
End Property
Public Property Get gF1281DID() As String
On Error GoTo ErrHandle
   
   gF1281DID = mF1281DId

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_gF1281DID")
   Err.Raise gErrhandler.LastErrNo, "PropGet_gF1281DID", gErrhandler.LastErrMsg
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
Public Property Get gORG_ID() As String
On Error GoTo ErrHandle
   
   gORG_ID = mORG_ID

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_gORG_ID")
   Err.Raise gErrhandler.LastErrNo, "PropGet_gORG_ID", gErrhandler.LastErrMsg
End Property

Public Property Let gORG_ID(ByVal pData As String)
On Error GoTo ErrHandle
   
   mORG_ID = pData

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_gORG_ID")
   Err.Raise gErrhandler.LastErrNo, "PropLet_gORG_ID", gErrhandler.LastErrMsg
End Property
Public Property Get gORG_CENTER() As String
On Error GoTo ErrHandle
   
   gORG_CENTER = mORG_CENTER

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_gORG_CENTER")
   Err.Raise gErrhandler.LastErrNo, "PropGet_gORG_CENTER", gErrhandler.LastErrMsg
End Property

Public Property Let gORG_CENTER(ByVal pData As String)
On Error GoTo ErrHandle
   
   mORG_CENTER = pData

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_gORG_CENTER")
   Err.Raise gErrhandler.LastErrNo, "PropLet_gORG_CENTER", gErrhandler.LastErrMsg
End Property
Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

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
Dim Errcode As Long
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call InitForm_Style(Me, True, True, True)

   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   Set mGridEX = New CGridEX
   Set mArray = New CgrdArray
      
   Call initGrid
   cmdChoose.enabled = False
   mFromLoad = True
   

   If mFromLoad Then
      If Not LoadData(Errcode) Then
         mArray.Clear
         mGridEX.Rebind
         m_Cancel = True
         GoTo BEFORE_EXIT
      Else
         m_Cancel = False
         mFromLoad = False
         If mArray.ItemCount > 0 Then
            cmdChoose.Visible = True
            cmdChoose.enabled = True
         Else
            cmdChoose.Visible = True
            cmdChoose.enabled = False
         End If
      End If
   End If
   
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
    Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "F1281_D_ID", 1, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่สัญญา/หนังสืออนุมัติ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่สัญญา", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ตรวจรับ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ครั้งที่ตรวจรับ", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทเครื่องจักรกล", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยี่ห้อเครื่องจักรกล", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รุ่นเครื่องจักรกล", 4, jgexAlignLeft)
  
   m_TotalWidth = 14
   
   Call CrateGrid(GridCon_Detail, m_GXColumns, m_TotalWidth)
   
   Call mArray.init(CONST_COL_COUNT)
   Call mGridEX.InitObject(GridCon_Detail, mArray, , False)

   mGridEX.AutoSortColumn = False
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
       mF1281DId = mArray.data(GridCon_Detail.RowIndex(GridCon_Detail.row), CONST_F1281_D_ID)
      m_Cancel = False
'      Unload Me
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
      If mArray.ItemCount <> 0 Then
          mF1281DId = mArray.data(GridCon_Detail.RowIndex(GridCon_Detail.row), CONST_F1281_D_ID)
         
         m_Cancel = False
'         Unload Me
         Me.Hide
      End If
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

Private Function LoadData(ByRef Errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim pData() As String
Dim sCon_no As String, sCon_no_like As String
Dim sDateFrom As String
Dim sDateTo As String
Dim cls As clsPipeData
Dim i As Long

   LoadData = False

   mArray.Clear
   mGridEX.Rebind
   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Trim$(mBUDGET_EQUIP_TYPE) <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", mBUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", mORG_CENTER) Then GoTo BEFORE_EXIT
   

   If Not CallService(gSaSc, "E1_LstF128_1", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
    If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   'Output Data
   sData = SASDGetValue(gSaSc, rcode, "RECORD_COUNT")
   RowCount = val(sData)
   
   Set cls = New clsPipeData
   
   If Not cls.init(gSaSc, ColumnPipe, RowCount, CONST_COL_COUNT, rcode) Then GoTo BEFORE_EXIT
   
   Call cls.SetValue(CONST_F1281_D_ID, "F1281_D_ID")
   Call cls.SetValue(CONST_EQ_CON_NO, "EQ_CON_NO")
   Call cls.SetValue(CONST_DOC_DATE, "DOC_DATE")
   Call cls.SetValue(CONST_RECEIPT_DATE, "RECEIPT_DATE")
   Call cls.SetValue(CONST_RECEIPT_ORDER, "RECEIPT_ORDER")
   Call cls.SetValue(CONST_EQ_TYPE_NAME, "EQ_TYPE_NAME")
   Call cls.SetValue(CONST_EQ_MAKE_NAME, "EQ_MAKE_NAME")
   Call cls.SetValue(CONST_EQ_MODEL_NAME, "EQ_MODEL_NAME")


   For i = 0 To RowCount - 1
      ReDim pData(CONST_COL_COUNT - 1) As String
      pData(CONST_F1281_D_ID) = cls.GetValue(CONST_F1281_D_ID)
      pData(CONST_EQ_CON_NO) = cls.GetValue(CONST_EQ_CON_NO)
      pData(CONST_DOC_DATE) = ThaiDate(cls.GetValue(CONST_DOC_DATE))
      pData(CONST_RECEIPT_DATE) = ThaiDate(cls.GetValue(CONST_RECEIPT_DATE))
      pData(CONST_RECEIPT_ORDER) = cls.GetValue(CONST_RECEIPT_ORDER)
      pData(CONST_EQ_TYPE_NAME) = cls.GetValue(CONST_EQ_TYPE_NAME)
      pData(CONST_EQ_MAKE_NAME) = cls.GetValue(CONST_EQ_MAKE_NAME)
      pData(CONST_EQ_MODEL_NAME) = cls.GetValue(CONST_EQ_MODEL_NAME)

      mArray.Add pData
   Next i
   
   mGridEX.Rebind
   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   If Not cls Is Nothing Then Set cls = Nothing
   
   
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function





