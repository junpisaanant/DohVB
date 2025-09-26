VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS129 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ข้อมูลรหัสเครื่องจักรกล"
   ClientHeight    =   6300
   ClientLeft      =   105
   ClientTop       =   675
   ClientWidth     =   10710
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6300
   ScaleWidth      =   10710
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtRemark 
      Height          =   315
      Left            =   3360
      MaxLength       =   50
      TabIndex        =   1
      Top             =   60
      Width           =   7215
   End
   Begin VB.ComboBox cboOption 
      Height          =   315
      ItemData        =   "frmEMSS129.frx":0000
      Left            =   540
      List            =   "frmEMSS129.frx":000D
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   60
      Width           =   2760
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   120
      TabIndex        =   3
      Top             =   5865
      Width           =   1230
   End
   Begin VB.CommandButton cmdEnd 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   9360
      TabIndex        =   4
      Top             =   5880
      Width           =   1230
   End
   Begin GridEX20.GridEX GridMake 
      Height          =   5175
      Left            =   120
      TabIndex        =   2
      Top             =   510
      Width           =   10455
      _ExtentX        =   18441
      _ExtentY        =   9128
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      TabKeyBehavior  =   1
      HideSelection   =   2
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      SelectionStyle  =   1
      AllowEdit       =   0   'False
      BorderStyle     =   2
      GroupByBoxVisible=   0   'False
      ItemCount       =   0
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   4
      Column(1)       =   "frmEMSS129.frx":0064
      Column(2)       =   "frmEMSS129.frx":01E0
      Column(3)       =   "frmEMSS129.frx":0330
      Column(4)       =   "frmEMSS129.frx":0468
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS129.frx":05A4
      FormatStyle(2)  =   "frmEMSS129.frx":0700
      FormatStyle(3)  =   "frmEMSS129.frx":07B0
      FormatStyle(4)  =   "frmEMSS129.frx":0864
      FormatStyle(5)  =   "frmEMSS129.frx":093C
      FormatStyle(6)  =   "frmEMSS129.frx":09F4
      ImageCount      =   0
      PrinterProperties=   "frmEMSS129.frx":0AD4
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "เรียง"
      Height          =   195
      Left            =   120
      TabIndex        =   5
      Top             =   60
      Width           =   345
   End
End
Attribute VB_Name = "frmEMSS129"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS129"
Private Const SCREEN_ID = "EMSS129"
Private Const TITLE_NAME = "ข้อมูลรหัสเครื่องจักรกล"

Private msData() As String
Private mlRowCount As Long
Private mEQ_TYPE_CODE As String
Private mEQ_TYPE_NAME As String
Private mGridEX As CGridEX
Private mArray As CgrdArray
Private m_Cancel As Boolean
Private m_RowId As String
Private mFromLoad As Boolean
Private m_Desc As String
Private m_FRMCancel As Boolean
Private m_OPTION_STATUS As Boolean

Public Property Let gOPTION_STATUS(pData As Boolean)
   m_OPTION_STATUS = pData
End Property
Public Property Get LoadFormCancel() As Boolean
        LoadFormCancel = m_FRMCancel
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

Public Property Get gId() As String
On Error GoTo ErrHandle
      gId = m_RowId
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_gBrandId")
   Err.Raise gErrhandler.LastErrNo, "PropGet_gBrandId", gErrhandler.LastErrMsg
End Property

Public Property Get gDesc() As String
On Error GoTo ErrHandle
      gDesc = m_Desc
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_gBrandId")
   Err.Raise gErrhandler.LastErrNo, "PropGet_gBrandId", gErrhandler.LastErrMsg
End Property

Public Property Get EQ_TYPE_CODE() As String
On Error GoTo ErrHandle

   EQ_TYPE_CODE = mEQ_TYPE_CODE
   
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_EQ_TYPE_CODE")
   Err.Raise gErrhandler.LastErrNo, "PropGet_EQ_TYPE_CODE", gErrhandler.LastErrMsg
End Property

Public Property Let EQ_TYPE_CODE(ByVal pData As String)
On Error GoTo ErrHandle
   
   mEQ_TYPE_CODE = pData
   
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_EQ_TYPE_CODE")
   Err.Raise gErrhandler.LastErrNo, "PropLet_EQ_TYPE_CODE", gErrhandler.LastErrMsg
End Property

Public Property Get EQ_TYPE_NAME() As String
On Error GoTo ErrHandle

   EQ_TYPE_NAME = mEQ_TYPE_NAME

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_EQ_TYPE_NAME")
   Err.Raise gErrhandler.LastErrNo, "PropGet_EQ_TYPE_NAME", gErrhandler.LastErrMsg
End Property

Public Property Let EQ_TYPE_NAME(ByVal pData As String)
On Error GoTo ErrHandle

   mEQ_TYPE_NAME = pData

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_EQ_TYPE_NAME")
   Err.Raise gErrhandler.LastErrNo, "PropLet_EQ_TYPE_NAME", gErrhandler.LastErrMsg
End Property

Private Sub cboOption_Change()
On Error GoTo ErrHandle
Dim errcode As Long
   If Not mLock.LockUI Then
      Exit Sub
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboOption_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboOption_Click()
On Error GoTo ErrHandle
Dim errcode As Long
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If Not mFromLoad Then
      If Not LoadData(errcode) Then
         txtRemark.Text = ""
         mArray.Clear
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
   Call gErrhandler.LogError(MODULE_NAME, "cboOption_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdChoose_Click()
On Error GoTo ErrHandle


   If mArray.ItemCount <> 0 Then
      m_RowId = mArray.data(GridMake.RowIndex(GridMake.row), 0)
      m_Desc = mArray.data(GridMake.RowIndex(GridMake.row), 1)
      m_Cancel = False
      Unload Me
   Else
      Call GetResMsg(ERR_CODE_NO_DATA, , , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      cboOption.SetFocus
      GoTo BEFORE_EXIT
   End If


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdChoose_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdChoose_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdEnd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   m_Cancel = True
   Unload Me
   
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
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
Dim errcode As Long
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   
   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   Call InitForm_Style(Me, True, True, True)
   m_Cancel = True
   mFromLoad = True
   Set mGridEX = New CGridEX
   Set mArray = New CgrdArray
   Call initGrid
   If mFromLoad Then
      cboOption.listindex = 0
      If Not LoadData(errcode) Then
         txtRemark.Text = ""
         mArray.Clear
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
   Screen.MousePointer = vbDefault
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

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

   Call Grid_Init_Default(GridMake, False, True, True)
   
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสเครื่องจักรกล", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อเครื่องจักรกลภาษาไทย", 8, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อเครื่องจักรกลภาษาอังกฤษ", 8, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ให้บริการเช่า", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ใช้งาน", 2, jgexAlignCenter)
   
   'Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 2, jgexAlignCenter)
   m_TotalWidth = 27
      
   Call CrateGrid(GridMake, m_GXColumns, m_TotalWidth, 600)
   
   Call mArray.init(5)
   Call mGridEX.InitObject(GridMake, mArray, , True)
   
   mGridEX.ColumnFormat(1) = cfNone
   mGridEX.ColumnFormat(2) = cfNone
   mGridEX.ColumnFormat(3) = cfNone
   mGridEX.ColumnFormat(4) = cfNone
   'mGridEX.ColumnFormat(5) = cfNone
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
   Set mArray = Nothing
   Set frmEMSS129 = Nothing
   'm_OPTION_STATUS = False
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function LoadData(ByRef errcode As Long) As Boolean
On Error GoTo ErrHandle

Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim sChek As String
Dim pData(4) As String
Dim i As Long
Dim sOption As String
 
 
'1 = เรียงตามชื่อ(ภาษาไทย)
'2 = เรียงตามรหัส
'3=  เรียงตามชื่อ(ภาษาอังกฤษ)

If cboOption.listindex = 0 Then
   sOption = 2
ElseIf cboOption.listindex = 1 Then
   sOption = 1
Else
   sOption = 3
End If

LoadData = False

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", sOption) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "E1_LstEquipType", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
   sData = gSaSc.SASDGetValue(rcode, "RET_CODE")

   If val(sData) <> RET_OK Then
      sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   Else
      'Output Data
      mArray.Clear
      mGridEX.Rebind
      sData = gSaSc.SASDGetValue(rcode, "ROWS")
      RowCount = val(sData)
      For i = 0 To RowCount - 1
         'pData(0) = val(i) + 1
         pData(0) = SASDGetValue_Array(gSaSc, rcode, "EQ_TYPE_CODE", i)
         pData(1) = SASDGetValue_Array(gSaSc, rcode, "EQ_TYPE_NAME", i)
         pData(2) = SASDGetValue_Array(gSaSc, rcode, "EQ_TYPE_NAME_EN", i)
         
         If SASDGetValue_Array(gSaSc, rcode, "RENT_FLAG", i) = RENT_STATUS Then
            pData(3) = "ให้เช่า"
         Else
            pData(3) = "ไม่ให้เช่า"
         End If
         
         Select Case SASDGetValue_Array(gSaSc, rcode, "STATUS", i)
         Case "Y"
            pData(4) = "ใช้"
         Case "N"
            pData(4) = "ยกเลิก"
         End Select
         
         If m_OPTION_STATUS Then
            If pData(4) = "ใช้" Then mArray.Add pData
         Else
            mArray.Add pData
         End If
         
      Next i
      mGridEX.Rebind
   End If
   
   If mArray.ItemCount = 0 Then
      Call MsgBox(GetMsg(No_Data_Found), vbExclamation, MSG_TITLE_EXCLAMATION)
      cmdChoose.enabled = False
      GoTo BEFORE_EXIT
   End If
   
   LoadData = True

   Call gSaSc.SASDFree(pSASD)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub GridMake_DblClick()
On Error GoTo ErrHandle
   If mArray.ItemCount <> 0 Then
      m_RowId = mArray.data(GridMake.RowIndex(GridMake.row), 0)
      m_Desc = mArray.data(GridMake.RowIndex(GridMake.row), 1)
      m_Cancel = False
      Unload Me
   Else
      Call GetResMsg(ERR_CODE_NO_DATA, , , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      cboOption.SetFocus
      GoTo BEFORE_EXIT
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridMake_DblClick")
   Err.Raise gErrhandler.LastErrNo, "GridMake_DblClick", gErrhandler.LastErrMsg
End Sub

Private Sub GridMake_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle

   
   If KeyCode = 13 Then
      If mArray.ItemCount <> 0 Then
         m_RowId = mArray.data(GridMake.RowIndex(GridMake.row), 0)
         m_Desc = mArray.data(GridMake.RowIndex(GridMake.row), 1)
         m_Cancel = False
         Unload Me
      Else
         Call GetResMsg(ERR_CODE_NO_DATA, , , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         cboOption.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridMake_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRemark_GotFocus()
On Error GoTo ErrHandle

   'Call SetHighLightTextBox(txtRemark)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRemark_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtRemark_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtRemark_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
Dim lCol As Long
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyCode = 13 Then
      If mArray.ItemCount = 0 Then KeyCode = 0: GoTo BEFORE_EXIT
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
   
   If mArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   
   If KeyCode <> 13 Then
      sDatasearch = Trim$(txtRemark.Text)
      If cboOption.listindex = 0 Then
         lCol = 0
      ElseIf cboOption.listindex = 1 Then
         lCol = 1
      ElseIf cboOption.listindex = 2 Then
         lCol = 2
      End If
      GridMake.row = mArray.FindPattern(lCol, sDatasearch)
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

