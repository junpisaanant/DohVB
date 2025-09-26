VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS120_1 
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
   Begin VB.CheckBox chkAllRow 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เลือกทั้งหมด"
      Height          =   255
      Left            =   120
      MaskColor       =   &H00FFFFFF&
      TabIndex        =   6
      Top             =   480
      Width           =   2415
   End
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
      ItemData        =   "frmEMSS120_1.frx":0000
      Left            =   540
      List            =   "frmEMSS120_1.frx":000D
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
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   9360
      TabIndex        =   4
      Top             =   5880
      Width           =   1230
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4975
      Left            =   120
      TabIndex        =   2
      Top             =   810
      Width           =   10455
      _ExtentX        =   18441
      _ExtentY        =   8784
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
      Column(1)       =   "frmEMSS120_1.frx":0064
      Column(2)       =   "frmEMSS120_1.frx":01E0
      Column(3)       =   "frmEMSS120_1.frx":0330
      Column(4)       =   "frmEMSS120_1.frx":0468
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS120_1.frx":05A4
      FormatStyle(2)  =   "frmEMSS120_1.frx":0700
      FormatStyle(3)  =   "frmEMSS120_1.frx":07B0
      FormatStyle(4)  =   "frmEMSS120_1.frx":0864
      FormatStyle(5)  =   "frmEMSS120_1.frx":093C
      FormatStyle(6)  =   "frmEMSS120_1.frx":09F4
      ImageCount      =   0
      PrinterProperties=   "frmEMSS120_1.frx":0AD4
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "เรียง"
      Height          =   195
      Left            =   120
      TabIndex        =   5
      Top             =   120
      Width           =   345
   End
End
Attribute VB_Name = "frmEMSS120_1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS120_1"
Private Const SCREEN_ID = "EMSS120_1"
Private Const TITLE_NAME = "ข้อมูลรหัสเครื่องจักรกล"

Private msData() As String
Private mlRowCount As Long
Private mEQ_TYPE_CODE As String
Private mEQ_TYPE_NAME As String
Private mGridEX As CGridEX
Private mArray As CgrdArray
Private mRealKeys As Dictionary
Private m_Cancel As Boolean
Private m_RowId As String
Private mFromLoad As Boolean
Private m_Desc As String
'Private m_FRMCancel As Boolean
Private m_OPTION_STATUS As Boolean
Private globIsClickEvent As Boolean
Private smf As clsSMFStore

Public Property Let gOPTION_STATUS(pData As Boolean)
   m_OPTION_STATUS = pData
End Property
'Public Property Get LoadFormCancel() As Boolean
'   LoadFormCancel = m_FRMCancel
'End Property

Public Property Get SelectCancel() As Boolean
On Error GoTo errHandle
   SelectCancel = m_Cancel
BEFORE_EXIT:
   Exit Property
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_SelectCancel")
   Err.Raise gErrhandler.LastErrNo, "PropGet_SelectCancel", gErrhandler.LastErrMsg
End Property

Public Property Get gId() As String
On Error GoTo errHandle
   gId = m_RowId
BEFORE_EXIT:
   Exit Property
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_gBrandId")
   Err.Raise gErrhandler.LastErrNo, "PropGet_gBrandId", gErrhandler.LastErrMsg
End Property

Public Property Get gDesc() As String
On Error GoTo errHandle
   gDesc = m_Desc
BEFORE_EXIT:
   Exit Property
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_gBrandId")
   Err.Raise gErrhandler.LastErrNo, "PropGet_gBrandId", gErrhandler.LastErrMsg
End Property

Public Property Get EQ_TYPE_CODE() As String
On Error GoTo errHandle
   EQ_TYPE_CODE = mEQ_TYPE_CODE
BEFORE_EXIT:
   Exit Property
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_EQ_TYPE_CODE")
   Err.Raise gErrhandler.LastErrNo, "PropGet_EQ_TYPE_CODE", gErrhandler.LastErrMsg
End Property

Public Property Let EQ_TYPE_CODE(ByVal pData As String)
On Error GoTo errHandle
   mEQ_TYPE_CODE = pData
BEFORE_EXIT:
   Exit Property
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_EQ_TYPE_CODE")
   Err.Raise gErrhandler.LastErrNo, "PropLet_EQ_TYPE_CODE", gErrhandler.LastErrMsg
End Property

Public Property Get EQ_TYPE_NAME() As String
On Error GoTo errHandle
   EQ_TYPE_NAME = mEQ_TYPE_NAME
BEFORE_EXIT:
   Exit Property
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_EQ_TYPE_NAME")
   Err.Raise gErrhandler.LastErrNo, "PropGet_EQ_TYPE_NAME", gErrhandler.LastErrMsg
End Property

Public Property Let EQ_TYPE_NAME(ByVal pData As String)
On Error GoTo errHandle
   mEQ_TYPE_NAME = pData
BEFORE_EXIT:
   Exit Property
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_EQ_TYPE_NAME")
   Err.Raise gErrhandler.LastErrNo, "PropLet_EQ_TYPE_NAME", gErrhandler.LastErrMsg
End Property
Public Property Get selectedTypeCodeArray() As String()
On Error GoTo errHandle
   selectedTypeCodeArray = smf.selectedRowKeysArray
BEFORE_EXIT:
   Exit Property
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_selectedTypeCodeArray")
   Err.Raise gErrhandler.LastErrNo, "PropGet_selectedTypeCodeArray", gErrhandler.LastErrMsg
End Property

Public Property Get selectedTypeCode() As Dictionary
On Error GoTo errHandle
'    Set selectedTypeCode = smf.getCollection
   Set selectedTypeCode = smf.getSelectedRowKeys
BEFORE_EXIT:
   Exit Property
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_selectedTypeCode")
   Err.Raise gErrhandler.LastErrNo, "PropGet_selectedTypeCode", gErrhandler.LastErrMsg
End Property

Public Property Let selectedTypeCode(ByVal keys As Dictionary)
On Error GoTo errHandle
   If Not keys Is Nothing Then
      Set mRealKeys = keys
   Else
      Set mRealKeys = New Dictionary
   End If

BEFORE_EXIT:
   Exit Property
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_selectedTypeCode")
   Err.Raise gErrhandler.LastErrNo, "PropLet_selectedTypeCode", gErrhandler.LastErrMsg
End Property

Private Sub cboOption_Change()
On Error GoTo errHandle
   Dim Errcode As Long
   If Not mLock.LockUI Then
      Exit Sub
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboOption_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboOption_Click()
On Error GoTo errHandle
   Dim Errcode As Long
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not mFromLoad Then
      If Not LoadData(Errcode) Then
         txtRemark.Text = ""
         'mArray.Clear
         Call smf.dtArray_Clear
         mGridEX.Rebind
         mLock.UnlockUI
         txtRemark.SetFocus
         cmdChoose.enabled = False
      Else
         txtRemark.Text = ""
         mLock.UnlockUI
         txtRemark.SetFocus
         'cmdChoose.enabled = True
         If grdData.RowCount > 0 Then
            cmdChoose.enabled = smf.selectedRowCount
         Else
            cmdChoose.enabled = False
         End If
      End If
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboOption_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdChoose_Click()
On Error GoTo errHandle

    mRealKeys.RemoveAll
    'Set mRealKeys = smf.getCollection
    Set mRealKeys = smf.getSelectedRowKeys
    m_Desc = smf.getSelectedItemDesc(2)
    
    m_Cancel = False
    Unload Me

'   If mArray.ItemCount <> 0 Then
'      m_RowId = mArray.data(grdData.RowIndex(grdData.row), 1)
'      m_Desc = mArray.data(grdData.RowIndex(grdData.row), 2)
'      m_Cancel = False
'      Unload Me
'   Else
'      Call GetResMsg(ERR_CODE_NO_DATA, , , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      cboOption.SetFocus
'      GoTo BEFORE_EXIT
'   End If
BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdChoose_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdChoose_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdClose_Click()
On Error GoTo errHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   m_Cancel = True
   Unload Me

BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Activate()
On Error GoTo errHandle
   mLock.UnlockUI
   txtRemark.SetFocus
BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo errHandle
   Dim Errcode As Long
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   Call InitForm_Style(Me, True, True, True)
   'Call cloneCollection(mRealKeys, mTmpCollection)
   m_Cancel = True
   mFromLoad = True
   globIsClickEvent = True
   Set mGridEX = New CGridEX
   Set mArray = New CgrdArray
   Set smf = New clsSMFStore

   If mRealKeys.count > 1 Then
      Call smf.setSelectedRowKeys(mRealKeys)
   Else
      Call smf.clearSelectedRowKeys
      Set mRealKeys = New Dictionary
      cmdChoose.enabled = False
   End If

   Call initGrid
   If mFromLoad Then
      cboOption.listindex = 0
      If Not LoadData(Errcode) Then
         txtRemark.Text = ""
         mArray.Clear
         mGridEX.Rebind
         m_Cancel = True
         cmdChoose.enabled = False
         GoTo BEFORE_EXIT
      Else
         m_Cancel = False
         mFromLoad = False
         'cmdChoose.enabled = True
      End If
   End If
   Screen.MousePointer = vbDefault
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub initGrid()
On Error GoTo errHandle
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสเครื่องจักรกล", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อเครื่องจักรกลภาษาไทย", 8, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อเครื่องจักรกลภาษาอังกฤษ", 8, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ให้บริการเช่า", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ใช้งาน", 2, jgexAlignCenter)

   'Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 2, jgexAlignCenter)
   m_TotalWidth = 27

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 600)

   'Call mArray.init(6)
   Call smf.dtArray_Init(6)
   'Call mGridEX.InitObject(grdData, mArray, , True)
   Call mGridEX.InitObject(grdData, smf.dtArray, , True)

   mGridEX.ColumnFormat(1) = cfNone
   mGridEX.ColumnFormat(2) = cfNone
   mGridEX.ColumnFormat(3) = cfNone
   mGridEX.ColumnFormat(4) = cfNone
   mGridEX.ColumnFormat(5) = cfNone
   mGridEX.AutoSortColumn = False
   mGridEX.NotColumnResize = True
   grdData.AllowEdit = True

BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo errHandle
   Set mLock = Nothing
   Set mGridEX = Nothing
   Set mArray = Nothing
   Set frmEMSS120_1 = Nothing
   'm_OPTION_STATUS = False
BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function LoadData(ByRef Errcode As Long) As Boolean
On Error GoTo errHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim sData As String
   Dim sChek As String
   Dim pData(5) As String
   Dim i As Long
   Dim sOption As String
   Dim chkTypeCode As Variant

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
      'mArray.Clear
      smf.dtArray_Clear
      mGridEX.Rebind
      sData = gSaSc.SASDGetValue(rcode, "ROWS")
      RowCount = val(sData)
      For i = 0 To RowCount - 1
         'pData(0) = val(i) + 1
         pData(0) = smf.GRID_UNCHECKED
         pData(1) = SASDGetValue_Array(gSaSc, rcode, "EQ_TYPE_CODE", i)
         pData(2) = SASDGetValue_Array(gSaSc, rcode, "EQ_TYPE_NAME", i)
         pData(3) = SASDGetValue_Array(gSaSc, rcode, "EQ_TYPE_NAME_EN", i)

        If smf.isRowChecked(pData(1)) Then
            pData(0) = smf.GRID_CHECKED
        End If

         If SASDGetValue_Array(gSaSc, rcode, "RENT_FLAG", i) = RENT_STATUS Then
            pData(4) = "ให้เช่า"
         Else
            pData(4) = "ไม่ให้เช่า"
         End If

         Select Case SASDGetValue_Array(gSaSc, rcode, "STATUS", i)
         Case "Y"
            pData(5) = "ใช้"
         Case "N"
            pData(5) = "ยกเลิก"
         End Select

         If m_OPTION_STATUS Then
            If pData(5) = "ใช้" Then smf.newRow pData
         Else
            smf.newRow pData
         End If
      Next i
      mGridEX.Rebind
   End If

   If smf.isDataEmpty Then
      Call MsgBox(GetMsg(No_Data_Found), vbExclamation, MSG_TITLE_EXCLAMATION)
      cmdChoose.enabled = False
      GoTo BEFORE_EXIT
   End If

   If smf.allChecked Then
      chkAllRow.value = checked
   End If
   LoadData = True

   Call gSaSc.SASDFree(pSASD)

BEFORE_EXIT:
   Exit Function
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub grdData_Click()
On Error GoTo errHandle
   Dim clickedCol As Long
   Dim clickedRowChecked As Boolean
   globIsClickEvent = False
   If grdData.RowCount > 0 Then
      clickedCol = grdData.COL

      clickedRowChecked = grdData.value(1) = smf.GRID_CHECKED
      'clickedRowChecked = smf.isRowChecked(grdData.value(2))

      If clickedCol <> 1 Then
         'Call toggleRowChk
      Else
        If clickedRowChecked Then
            Call addCurrTypeCodeToTmp
        Else
            Call removeCurrTypeCodeFromTmp
        End If
      End If
      cmdChoose.enabled = smf.selectedRowCount
   End If
   globIsClickEvent = True
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo errHandle
   If KeyCode = vbKeyReturn Then

      Set mRealKeys = smf.getSelectedRowKeys
      m_Desc = smf.getSelectedItemDesc(2)

      m_Cancel = False
      Unload Me
'     If mArray.ItemCount <> 0 Then
'        m_RowId = mArray.data(grdData.RowIndex(grdData.row), 0)
'        m_Desc = mArray.data(grdData.RowIndex(grdData.row), 1)
'        m_Cancel = False
'        Unload Me
'     Else
'        Call GetResMsg(ERR_CODE_NO_DATA, , , vbExclamation, MSG_TITLE_EXCLAMATION)
'        mLock.UnlockUI
'        cboOption.SetFocus
'        GoTo BEFORE_EXIT
'     End If
   End If

BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRemark_GotFocus()
On Error GoTo errHandle

   'Call SetHighLightTextBox(txtRemark)

BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRemark_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtRemark_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtRemark_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo errHandle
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
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRemark_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRemark_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo errHandle
   Dim lCol As Long
   Dim sDatasearch As String
   If Not mLock.LockUI Then
      Exit Sub
   End If

   'If mArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   If smf.isDataEmpty Then GoTo BEFORE_EXIT

   If KeyCode <> 13 Then
      sDatasearch = Trim$(txtRemark.Text)
      If cboOption.listindex = 0 Then
         lCol = 1
      ElseIf cboOption.listindex = 1 Then
         lCol = 2
      ElseIf cboOption.listindex = 2 Then
         lCol = 3
      End If
      'grdData.row = mArray.FindPattern(lCol, sDatasearch)
      Dim foundRow As Long
      foundRow = smf.dtArray.FindPattern(lCol, sDatasearch)
      grdData.row = foundRow
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRemark_KeyUp")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkAllRow_Click()
On Error GoTo errHandle
   Dim i As Long

   If globIsClickEvent Then
      Call smf.processAllCheck(chkAllRow.value = checked)
      grdData.Rebind
   End If

   If grdData.RowCount > 0 Then
      cmdChoose.enabled = smf.selectedRowCount
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
errHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub toggleRowChk()
On Error GoTo errHandle
   If smf.isRowChecked(grdData.value(2)) Then
      Call unChkCurrRow
   Else
      Call chkCurrRow
   End If

BEFORE_EXIT:
    Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "toggleRowChk")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkCurrRow()
On Error GoTo errHandle
   grdData.value(1) = smf.GRID_CHECKED
   Call addCurrTypeCodeToTmp

BEFORE_EXIT:
    Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkCurrRow")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub unChkCurrRow()
On Error GoTo errHandle
   grdData.value(1) = smf.GRID_UNCHECKED
   Call removeCurrTypeCodeFromTmp

BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "unChkCurrRow")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub addCurrTypeCodeToTmp()
On Error GoTo errHandle
   Dim key As String
   key = CStr(grdData.value(2))
   Call smf.addSelectedRowKey(key)

   If Not globIsClickEvent Then
      Call handleChkAllRow
   End If

BEFORE_EXIT:
    Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "addCurrTypeCodeToTmp")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub removeCurrTypeCodeFromTmp()
On Error GoTo errHandle
   Dim key As String
   key = grdData.value(2)
   Call smf.removeSelectedRowKey(key)

   If Not globIsClickEvent Then
     Call handleChkAllRow
   End If
BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "removeCurrTypeCodeFromTmp")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cloneDictionary(ByRef src As Dictionary, ByRef dst As Dictionary)
On Error GoTo errHandle
   Dim v As Variant
   If Not dst Is Nothing Then
      dst.RemoveAll
   Else
      Set dst = New Dictionary
   End If

   For Each v In src.Items
      dst.Add CStr(v), CStr(v)
   Next

BEFORE_EXIT:
   Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cloneDictionary")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub handleChkAllRow()
On Error GoTo errHandle
   Dim eqItemCount As Boolean
   Dim isChecked As Boolean

   eqItemCount = smf.allChecked
   isChecked = (chkAllRow.value = vbChecked)

   globIsClickEvent = False
   If eqItemCount And Not isChecked Then
      chkAllRow.value = checked
   ElseIf Not eqItemCount And isChecked Then
      chkAllRow.value = Unchecked
   End If
   globIsClickEvent = True

BEFORE_EXIT:
    Exit Sub
errHandle:
   Call gErrhandler.LogError(MODULE_NAME, "handleChkAllRow")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
