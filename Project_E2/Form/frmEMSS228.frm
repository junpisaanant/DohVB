VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS228 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   4830
   ClientLeft      =   105
   ClientTop       =   675
   ClientWidth     =   9225
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4830
   ScaleWidth      =   9225
   StartUpPosition =   1  'CenterOwner
   Begin VB.ComboBox cboEng_id 
      Height          =   315
      Left            =   780
      Style           =   2  'Dropdown List
      TabIndex        =   4
      Top             =   120
      Width           =   1920
   End
   Begin VB.TextBox txtRemark 
      Height          =   330
      Left            =   2760
      TabIndex        =   2
      Top             =   120
      Width           =   6345
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   120
      TabIndex        =   1
      Top             =   4380
      Width           =   1230
   End
   Begin VB.CommandButton cmdEnd 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   7860
      TabIndex        =   0
      Top             =   4380
      Width           =   1230
   End
   Begin GridEX20.GridEX GridData 
      Height          =   3735
      Left            =   120
      TabIndex        =   5
      Top             =   600
      Width           =   8985
      _ExtentX        =   15849
      _ExtentY        =   6588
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
      Column(1)       =   "frmEMSS228.frx":0000
      Column(2)       =   "frmEMSS228.frx":013C
      Column(3)       =   "frmEMSS228.frx":0288
      Column(4)       =   "frmEMSS228.frx":03B4
      Column(5)       =   "frmEMSS228.frx":04D4
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS228.frx":05F4
      FormatStyle(2)  =   "frmEMSS228.frx":0750
      FormatStyle(3)  =   "frmEMSS228.frx":0800
      FormatStyle(4)  =   "frmEMSS228.frx":08B4
      FormatStyle(5)  =   "frmEMSS228.frx":098C
      FormatStyle(6)  =   "frmEMSS228.frx":0A44
      ImageCount      =   0
      PrinterProperties=   "frmEMSS228.frx":0B24
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "เรียง"
      Height          =   195
      Left            =   300
      TabIndex        =   3
      Top             =   150
      Width           =   345
   End
End
Attribute VB_Name = "frmEMSS228"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS228"
Private Const SCREEN_ID = "EMSS228"
Private Const TITLE_NAME = "ค้นหากลุ่มเครื่องจักรกล"

Private mGridEX As CGridEX
Private MArray As CgrdArray
Private m_Cancel As Boolean
Private m_FRMCancel As Boolean
Private mFromLoad As Boolean
Private mEQ_TYPE_CODE As String
Private mRENT_GROUP_CODE As String
Private mRENT_GROUP_NAME As String
Private mLoadDataSuccess As Boolean
Private Const CONST_COL_COUNT = 5
Private Const CONST_COUNT = 0
Private Const CONST_EQ_TYPE_CODE = 1
Private Const CONST_RENT_GROUP_CODE = 2
Private Const CONST_RENT_GROUP_NAME = 3
'Private Const CONST_RENT_TYPE_CODE = 4
Private Const CONST_STD_TIME = 4

Private m_OPTION_STATUS As Boolean
Public Property Let gOPTION_STATUS(pData As Boolean)
   m_OPTION_STATUS = pData
End Property
Public Property Get LoadDataSuccess() As Boolean
   LoadDataSuccess = mLoadDataSuccess
End Property
Public Property Let EQ_TYPE_CODE(ByVal pData As String)
   mEQ_TYPE_CODE = pData
End Property
Public Property Get LoadFormCancel() As Boolean
      LoadFormCancel = m_FRMCancel
End Property
Public Property Get SelectCancel() As Boolean
      SelectCancel = m_Cancel
End Property
Public Property Get RENT_GROUP_CODE() As String
      RENT_GROUP_CODE = mRENT_GROUP_CODE
End Property
Public Property Get RENT_GROUP_NAME() As String
      RENT_GROUP_NAME = mRENT_GROUP_NAME
End Property
Private Sub cmdChoose_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not MyChooseClick Then GoTo BEFORE_EXIT
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdChoose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function MyChooseClick() As Boolean
On Error GoTo ErrHandle

   MyChooseClick = False
   
   If MArray.ItemCount <> 0 Then
      mRENT_GROUP_CODE = MArray.data(GridData.RowIndex(GridData.row), CONST_RENT_GROUP_CODE)
      mRENT_GROUP_NAME = MArray.data(GridData.RowIndex(GridData.row), CONST_RENT_GROUP_NAME)
      m_Cancel = False
      Unload Me
'   Else
'      Call GetResMsg(ERR_CODE_NO_DATA, , , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      GoTo BEFORE_EXIT
   End If

   MyChooseClick = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyChooseClick")
   Err.Raise gErrhandler.LastErrNo, "MyChooseClick", gErrhandler.LastErrMsg
End Function


Private Sub Form_Load()
On Error GoTo ErrHandle
Dim Errcode As Long
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   Call InitForm_Style(Me, True, True, True)
   mFromLoad = True
   Set mGridEX = New CGridEX
   Set MArray = New CgrdArray
   Call SetCombo
   Call initGrid
   If mFromLoad Then
      cboEng_id.listindex = 0
      If Not LoadData(Errcode) Then
         txtRemark.Text = ""
         MArray.Clear
         mGridEX.Rebind
         m_FRMCancel = True
         cmdChoose.enabled = False
         GoTo BEFORE_EXIT
      Else
         m_FRMCancel = False
         mFromLoad = False
         cmdChoose.enabled = True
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
Private Sub SetCombo()
On Error GoTo ErrHandle
   
   With cboEng_id
      .AddItem "ตามรหัส"
      .AddItem "ตามรายละเอียด"
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetCombo")
   Err.Raise gErrhandler.LastErrNo, "SetCombo", gErrhandler.LastErrMsg
End Sub
Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

   Call Grid_Init_Default(GridData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสเครื่องจักร", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "กลุ่มค่าเช่า", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายละเอียด", 5, jgexAlignLeft)
   'Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทค่าเช่า", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เวลามาตราฐาน", 2, jgexAlignRight)

   m_TotalWidth = 14

   Call CrateGrid(GridData, m_GXColumns, m_TotalWidth, 450)

   Call MArray.init(CONST_COL_COUNT)
   Call mGridEX.InitObject(GridData, MArray, , False)

   mGridEX.ColumnFormat(CONST_COUNT + 1) = cfNone
   mGridEX.ColumnFormat(CONST_EQ_TYPE_CODE + 1) = cfNone
   mGridEX.ColumnFormat(CONST_RENT_GROUP_CODE + 1) = cfNone
   mGridEX.ColumnFormat(CONST_RENT_GROUP_NAME + 1) = cfNone
   'mGridEX.ColumnFormat(CONST_RENT_TYPE_CODE + 1) = cfNone
   mGridEX.ColumnFormat(CONST_STD_TIME + 1) = cfNone

   mGridEX.AutoSortColumn = False
   mGridEX.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set mLock = Nothing
   Set mGridEX = Nothing
   Set MArray = Nothing
   Set frmEMSS228 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub
Private Sub cmdEnd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   m_Cancel = True
   Unload Me ' ค้นหาสัญญา
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEnd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle

   mLock.UnlockUI
   txtRemark.SetFocus
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   Err.Raise gErrhandler.LastErrNo, "Form_Activate", gErrhandler.LastErrMsg
End Sub
Private Sub GridData_DblClick()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not MyChooseClick Then GoTo BEFORE_EXIT

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "GridData_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub GridData_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = 13 Then
      If Not MyChooseClick Then GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "GridData_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRemark_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
Dim lCol As Long
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyCode = 13 Then
      If MArray.ItemCount = 0 Then KeyCode = 0: GoTo BEFORE_EXIT
      SendKeys "{TAB}"
      KeyCode = 0
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRemark_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtRemark_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
Dim lCol As Long
Dim sDatasearch As String
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If MArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   
   If KeyCode <> 13 Then
      sDatasearch = Trim$(txtRemark.Text)
      If cboEng_id.listindex = 0 Then
         lCol = 2
      ElseIf cboEng_id.listindex = 1 Then
         lCol = 3
      End If
      GridData.row = MArray.FindPattern(lCol, Trim$(sDatasearch), , False)
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRemark_KeyUp")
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
Dim sEQ_TYPE_CODE As String
Dim sSERVICE_OPTION As String
Dim sOPTION_STATUS As String
Dim i As Long
 
   LoadData = False
   mLoadDataSuccess = False
   sEQ_TYPE_CODE = Trim$(mEQ_TYPE_CODE)
   
   If cboEng_id.listindex = 0 Then
      sSERVICE_OPTION = "1"
   Else
      sSERVICE_OPTION = "2"
   End If
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE", sEQ_TYPE_CODE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", sSERVICE_OPTION) Then GoTo BEFORE_EXIT
   '--------If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E2_LstRentGroup", pSASD, 60)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E2_LstRentGroup" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not SASDAddVar(gSaSc, pSASD, "ROW_COUNT_M", RowCount) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSaSc, "E2_LstRentGroup", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   sData = gSaSc.SASDGetValue(rcode, "ROWS")
   RowCount = val(sData)
   MArray.Clear
   ReDim pData(CONST_COL_COUNT - 1) As String

   For i = 0 To RowCount - 1
      pData(CONST_COUNT) = val(i) + 1
      pData(CONST_EQ_TYPE_CODE) = SASDGetValue_Array(gSaSc, rcode, "EQ_TYPE_CODE", i)
      pData(CONST_RENT_GROUP_CODE) = SASDGetValue_Array(gSaSc, rcode, "RENT_GROUP_CODE", i)
      pData(CONST_RENT_GROUP_NAME) = SASDGetValue_Array(gSaSc, rcode, "RENT_GROUP_NAME", i)
      'pData(CONST_RENT_TYPE_CODE) = SASDGetValue_Array(gSASc, rcode, "RENT_TYPE_CODE", i)
      pData(CONST_STD_TIME) = Format_Number(SASDGetValue_Array(gSaSc, rcode, "STD_TIME", i), 0)
      sOPTION_STATUS = SASDGetValue_Array(gSaSc, rcode, "STATUS", i)
      If m_OPTION_STATUS Then
         If sOPTION_STATUS = gSTATUS_OK Then MArray.Add pData
      Else
         MArray.Add pData
      End If
   Next i

   mGridEX.Rebind
   If MArray.ItemCount = 0 Then
      Call MsgBox(GetMsg(No_Data_Found), vbExclamation, MSG_TITLE_EXCLAMATION)
      cmdChoose.enabled = False
      GoTo BEFORE_EXIT
   End If
   LoadData = True
   mLoadDataSuccess = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function
Private Sub cboEng_id_Click()
On Error GoTo ErrHandle
Dim Errcode As Long
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not mFromLoad Then
      If Not LoadData(Errcode) Then
         txtRemark.Text = ""
         MArray.Clear
         mGridEX.Rebind
         mLock.UnlockUI
         txtRemark.SetFocus
      Else
         txtRemark.Text = ""
         mLock.UnlockUI
         txtRemark.SetFocus
         cmdChoose.enabled = True
      End If
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboEng_id_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

