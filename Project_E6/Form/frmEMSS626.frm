VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS626 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาการซ่อมกรณีเร่งด่วน"
   ClientHeight    =   5925
   ClientLeft      =   3615
   ClientTop       =   3000
   ClientWidth     =   7185
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5925
   ScaleWidth      =   7185
   StartUpPosition =   1  'CenterOwner
   Begin VB.ComboBox cboSort 
      Height          =   315
      Left            =   900
      Style           =   2  'Dropdown List
      TabIndex        =   5
      Top             =   180
      Width           =   2175
   End
   Begin VB.TextBox txtData 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   3150
      TabIndex        =   0
      Top             =   165
      Width           =   3315
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   90
      TabIndex        =   2
      Top             =   5445
      Width           =   1230
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   5760
      TabIndex        =   3
      Top             =   5445
      Width           =   1230
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4695
      Left            =   120
      TabIndex        =   1
      Top             =   630
      Width           =   6900
      _ExtentX        =   12171
      _ExtentY        =   8281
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
      ColumnsCount    =   4
      Column(1)       =   "frmEMSS626.frx":0000
      Column(2)       =   "frmEMSS626.frx":0168
      Column(3)       =   "frmEMSS626.frx":02C4
      Column(4)       =   "frmEMSS626.frx":03E0
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS626.frx":050C
      FormatStyle(2)  =   "frmEMSS626.frx":0668
      FormatStyle(3)  =   "frmEMSS626.frx":0718
      FormatStyle(4)  =   "frmEMSS626.frx":07CC
      FormatStyle(5)  =   "frmEMSS626.frx":08A4
      FormatStyle(6)  =   "frmEMSS626.frx":095C
      ImageCount      =   0
      PrinterProperties=   "frmEMSS626.frx":0A3C
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "เรียง"
      Height          =   195
      Left            =   495
      TabIndex        =   4
      Top             =   225
      Width           =   345
   End
End
Attribute VB_Name = "frmEMSS626"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public mLogin As Boolean
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS626"
Private Const FORM_TITLE = "การซ่อมกรณีเร่งด่วนทั้งหมด"
Private Const SCREEN_ID = "EMSS626"
Private Const CONST_COL_COUNT = 7
Private Const CONST_NO = 0
Private Const CONST_DOC_NO = 1
Private Const CONST_DOH_NO = 2
Private Const CONST_DOC_DATE = 3
Private Const CONST_DOH_ID = 4
Private Const CONST_EM_REPAIR_ID = 5
Private Const CONST_REPAIR_TYPE_NAME = 6

Private sOption As String

'Private Const CONST_ORG_ID = 4
'Private Const CONST_BUDGET_TYPE = 5
'Private Const CONST_REPAIR_TYPE_NAME = 6
'Private Const CONST_EQ_SYSTEM_ID = 7
'Private Const CONST_AMOUT = 8
'Private Const CONST_DESC = 9
'Private Const CONST_REMARK = 10
'Private Const CONST_CREATE_USER = 11
'Private Const CONST_CREATE_DATE = 12
'Private Const CONST_UPDATE_USER = 13
'Private Const CONST_UPDATE_DATE = 14
'Private Const CONST_EM_REPAIR_ID = 15

Private m_lMousePointer As Long

Private mCGridEx As CGridEX
Private mCArray As CgrdArray

Private m_colClsEmRepair As Collection

Private mEM_REPAIR_ID As Long
Private mREPAIR_TYPE_NAME As String
Private mDOH_ID As Long
Private mDOH_NO As String
Private mDOC_NO As String
Private mDOC_DATE As String

Private mCancelLoad As Boolean

Private iModeOld As Enum_ScrMode

Private m_blnChoose As Boolean

'##################################################################################################
'### Property #### Property #### Property #### Property #### Property #### Property #### Property #
'##################################################################################################
Public Property Let ModeOld(pData As Enum_ScrMode)
   iModeOld = pData
End Property
Public Property Get ModeOld() As Enum_ScrMode
   ModeOld = iModeOld
End Property

Public Property Get Choose() As String
   Choose = m_blnChoose
End Property

Public Property Get ColClsEmRepair() As Collection
   Set ColClsEmRepair = m_colClsEmRepair
End Property

Public Property Get gEM_REPAIR_ID() As String
   gEM_REPAIR_ID = mEM_REPAIR_ID
End Property
Public Property Get gREPAIR_TYPE_NAME() As String
   gREPAIR_TYPE_NAME = mREPAIR_TYPE_NAME
End Property
Public Property Get gDOH_ID() As String
   gDOH_ID = mDOH_ID
End Property
Public Property Get gDOH_NO() As String
   gDOH_NO = mDOH_NO
End Property
Public Property Get gDOC_NO() As String
   gDOC_NO = mDOC_NO
End Property
Public Property Get gDOC_DATE() As String
   gDOC_DATE = mDOC_DATE
End Property
Public Property Get gCanCelLoadForm() As Boolean
   gCanCelLoadForm = mCancelLoad
End Property






'#################################################################################################
'##########  InterFace  ##########  InterFace  ##########  InterFace  ###########  InterFace  ####
'#################################################################################################
'-------------------------------------------------------------------------------------------------
'                                           Command_Button_Event
'-------------------------------------------------------------------------------------------------

Private Sub cmdChoose_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If MyChooseClick Then
      Me.Hide
   End If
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
'Dim o_EmRepair As clsEmergencyRepair
   MyChooseClick = False
   If Not grdData.Rowcount > 0 Then GoTo BEFORE_EXIT
   'Set o_EmRepair = New clsEmergencyRepair
   'Set m_colClsEmRepair = New Collection
   With grdData
      mEM_REPAIR_ID = mCArray(.row, CONST_EM_REPAIR_ID)
      mREPAIR_TYPE_NAME = mCArray(.row, CONST_REPAIR_TYPE_NAME)
      mDOH_ID = mCArray(.row, CONST_DOH_ID)
      mDOH_NO = mCArray(.row, CONST_DOH_NO)
      mDOC_NO = mCArray(.row, CONST_DOC_NO)
      mDOC_DATE = mCArray(.row, CONST_DOC_DATE)
   End With
   m_blnChoose = True
   MyChooseClick = True
BEFORE_EXIT:
   'Set o_EmRepair = Nothing
   Exit Function
ErrHandle:
   'Set o_EmRepair = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "MyChooseClick")
   Err.Raise gErrhandler.LastErrNo, "MyChooseClick", gErrhandler.LastErrMsg
End Function

Private Sub cmdClose_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   m_blnChoose = False
   Unload Me
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdClose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'------------------------------------------------------------------------------------------------
'                                           Form_Event
'------------------------------------------------------------------------------------------------
Private Sub Form_Load()
On Error GoTo ErrHandle
  
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   Me.Caption = FORM_TITLE & " [" & SCREEN_ID & "]"
   mCancelLoad = True
   Call AddItem
   Call InitForm_Style(Me, True, True)
   Call InitGrid
   cboSort.listindex = 0   'เข้า even cboSort_Click
   m_lMousePointer = Screen.MousePointer
   Screen.MousePointer = vbDefault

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
   Screen.MousePointer = m_lMousePointer
   Set mLock = Nothing
   Set mCGridEx = Nothing
   Set mCArray = Nothing
   Set frmEMSS626 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



'------------------------------------------------------------------------------------------------
'                                           Grid_Event
'------------------------------------------------------------------------------------------------
Private Sub grdData_DblClick()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If gGrdHitTest Then
      If grdData.ItemCount = 0 Then GoTo BEFORE_EXIT
      If MyChooseClick Then
         Me.Hide
      End If
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = 13 Then
      If MyChooseClick Then
         Me.Hide
      End If
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrHandle
   If Not grdData.HitTest(X, Y) = jgexHTColumnHeader Then
      gGrdHitTest = True
   Else
      gGrdHitTest = False
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_MouseUp")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


'------------------------------------------------------------------------------------------------
'                                           TextBox_Event
'------------------------------------------------------------------------------------------------
'Private Sub txtData_KeyUp(KeyCode As Integer, Shift As Integer)
'On Error GoTo ErrHandle
'Dim lCol As Long
'Dim sDatasearch As String
'   sDatasearch = txtData.Text
'   If cboSort.listindex = 0 Then
'      lCol = CONST_DOC_NO
'   ElseIf cboSort.listindex = 1 Then
'      lCol = CONST_DOH_ID
'   ElseIf cboSort.listindex = 2 Then
'      lCol = CONST_DOC_DATE
'   End If
'   grdData.Row = mCArray.FindPattern(lCol, sDatasearch)
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "txtData_KeyUp")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub

'##################################################################################################
'#####  Process Function  #####  Process Function  #####  Process Function  #####  Process Function
'##################################################################################################
Private Sub AddItem()
On Error GoTo ErrHandle
   
   cboSort.AddItem ("ตามเลขที่เอกสาร")
   cboSort.ItemData(0) = 0
   cboSort.AddItem ("ตามหมายเลขเครื่องจักรกล")
   cboSort.ItemData(1) = 1
   cboSort.AddItem ("ตามวันที่")
   cboSort.ItemData(2) = 2
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddItem")
   Err.Raise gErrhandler.LastErrNo, "AddItem", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray
   
   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เอกสาร", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เอกสาร", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขกรม", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสอ้างอิงการซ่อมเร่งด่วน", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อประเภทการซ่อม", 0, jgexAlignLeft, , , False)
   m_TotalWidth = 16

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)

   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   Call mCGridEx.Rebind
   mCGridEx.ColumnFormat(CONST_NO + 1) = cfNone
   mCGridEx.ColumnFormat(CONST_DOC_NO + 1) = cfNone
   mCGridEx.ColumnFormat(CONST_DOH_ID + 1) = cfNone
   mCGridEx.ColumnFormat(CONST_DOC_DATE + 1) = cfNone
   
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   
   

BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
    Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim lngOutCode As Long
Dim Rowcount As Long
Dim sData As String
Dim sType As String
Dim pData() As String
Dim i As Long
   LoadData = False

   If Not ValidateServiceOption Then
      GoTo BEFORE_EXIT
   End If

   mCArray.Clear
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then
      Call MsgBox("SASD Clear Fail", vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   sType = gCurrBudgetType
   
   If cboSort.listindex = 0 Then
      sOption = "1"
   ElseIf cboSort.listindex = 1 Then
      sOption = "2"
   ElseIf cboSort.listindex = 2 Then
      sOption = "3"
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", sOption) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
'    If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSASc, "E6_LstEmRepair", pSASD, lngOutCode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_List(gSASc, lngOutCode, , , True) Then
      GoTo BEFORE_EXIT
   End If
   sData = gSASc.SASDGetValue(lngOutCode, "ROW_COUNT")
   Rowcount = val(sData)
   
   If Rowcount > 0 Then
      Dim cls As clsPipeData
      Set cls = New clsPipeData
   
      With cls
         If Not .init(gSASc, ColumnPipe, Rowcount, CONST_COL_COUNT, lngOutCode) Then
            GoTo BEFORE_EXIT
         End If
         
         Call .SetValue(CONST_DOC_NO, "DOC_NO")
         Call .SetValue(CONST_DOH_ID, "DOH_ID")
         Call .SetValue(CONST_DOC_DATE, "DOC_DATE")
         Call .SetValue(CONST_DOH_NO, "DOH_NO")
         Call .SetValue(CONST_EM_REPAIR_ID, "EM_REPAIR_ID")
         Call .SetValue(CONST_REPAIR_TYPE_NAME, "REPAIR_TYPE_NAME")
   
         For i = 0 To Rowcount - 1
            ReDim pData(CONST_COL_COUNT - 1) As String
         
            pData(CONST_NO) = i + 1
            pData(CONST_DOC_NO) = .GetValue(CONST_DOC_NO)
            pData(CONST_DOH_ID) = .GetValue(CONST_DOH_ID)
            pData(CONST_DOC_DATE) = UserDateToThai(.GetValue(CONST_DOC_DATE))
            pData(CONST_DOH_NO) = ConvertToMachineCode(.GetValue(CONST_DOH_NO))
            pData(CONST_EM_REPAIR_ID) = .GetValue(CONST_EM_REPAIR_ID)
            pData(CONST_REPAIR_TYPE_NAME) = .GetValue(CONST_REPAIR_TYPE_NAME)
            
            mCArray.Add pData
         Next i
      End With
   End If

   mCGridEx.Rebind
   
   If Rowcount <> 0 Then
      LoadData = True
      mCancelLoad = False
   End If
   
   If Not SASDFree(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function ValidateServiceOption() As Boolean
On Error GoTo ErrHandle

   ValidateServiceOption = False

   If cboSort.listindex = 0 Then
      sOption = CONST_DOC_NO
   ElseIf cboSort.listindex = 1 Then
      sOption = CONST_DOH_ID
   ElseIf cboSort.listindex = 2 Then
      sOption = CONST_DOC_DATE
   End If
   
   ValidateServiceOption = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateServiceOption")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

'Private Sub cboSort_Change()
'On Error GoTo ErrHandle
'   If Not LoadData Then
'      GoTo BEFORE_EXIT
'   End If
'
'   mLock.UnlockUI
'   If Not txtData.Enabled Then
'      txtData.Enabled = True
'   End If
'   txtData.Text = ""
'   txtData.SetFocus
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "cboSort_Change")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub


Private Sub cboSort_Click()
On Error GoTo ErrHandle

   If grdData.Rowcount = 0 Then
      If Not LoadData Then
         GoTo BEFORE_EXIT
      End If
   Else
      If Not LoadData Then
         GoTo BEFORE_EXIT
      End If
      Call mySetFocus
   End If
  
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboSort_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mySetFocus()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   mLock.UnlockUI
   If Not txtData.Enabled Then
      txtData.Enabled = True
   End If
   txtData.Text = ""
   txtData.SetFocus
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mySetFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtData_GotFocus()
On Error GoTo ErrHandle
   If txtData.Text <> "" Then
      mLock.UnlockUI
      txtData.SelStart = 0
      txtData.SelLength = Len(txtData.Text)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtData_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtData_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
Dim lCol As Long
Dim sDatasearch As String
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = 13 Then
   
      If cboSort.listindex = 0 Then
         lCol = CONST_DOC_NO
      ElseIf cboSort.listindex = 1 Then
         lCol = CONST_DOH_ID
      ElseIf cboSort.listindex = 2 Then
         lCol = CONST_DOC_DATE
      End If
      
      If Trim$(txtData.Text) <> "" Then
         grdData.row = mCArray.FindPattern(lCol, txtData.Text)
         mLock.UnlockUI
         grdData.SetFocus
      Else
         grdData.row = 1
         mLock.UnlockUI
         grdData.SetFocus
      End If
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtData_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtData_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
Dim lCol As Long
Dim sDatasearch As String
   If KeyCode <> 13 Then
   
      sDatasearch = txtData.Text
      
      If cboSort.listindex = 0 Then
         lCol = CONST_DOC_NO
      ElseIf cboSort.listindex = 1 Then
         lCol = CONST_DOH_ID
      ElseIf cboSort.listindex = 2 Then
         lCol = CONST_DOC_DATE
      End If
      
      grdData.row = mCArray.FindPattern(lCol, sDatasearch)
      
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtData_KeyUp")
   Err.Raise gErrhandler.LastErrNo, "txtData_KeyUp", gErrhandler.LastErrMsg
End Sub



Private Function ConvertToMachineCode(ByVal sMCode As String) As String
On Error GoTo ErrHandle
   
   Dim OutCode As String
   Dim i As Integer
   
   ConvertToMachineCode = ""
   
   If Len(sMCode) = 0 Then
      GoTo BEFORE_EXIT
   ElseIf Len(sMCode) = 8 Then
      '"##-####-##"
      i = 2
      OutCode = Left$(sMCode, i)
      sMCode = Mid$(sMCode, i + 1)
      i = 4
      OutCode = OutCode & "-" & Left$(sMCode, i)
      sMCode = Mid$(sMCode, i + 1)
      i = 2
      OutCode = OutCode & "-" & Left$(sMCode, i)
      ConvertToMachineCode = OutCode
   ElseIf Len(sMCode) = 9 Then
      '"##-####-##-#"
      i = 2
      OutCode = Left$(sMCode, i)
      sMCode = Mid$(sMCode, i + 1)
      i = 4
      OutCode = OutCode & "-" & Left$(sMCode, i)
      sMCode = Mid$(sMCode, i + 1)
      i = 2
      OutCode = OutCode & "-" & Left$(sMCode, i)
      sMCode = Mid$(sMCode, i + 1)
      ConvertToMachineCode = OutCode & "-" & sMCode
   End If
   

BEFORE_EXIT:
   Exit Function
ErrHandle:
   ConvertToMachineCode = ""
   Call gErrhandler.LogError(MODULE_NAME, "ConvertToMachineCode")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function
