VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS628 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาประเภทพัสดุ"
   ClientHeight    =   5925
   ClientLeft      =   3495
   ClientTop       =   2895
   ClientWidth     =   7020
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5925
   ScaleWidth      =   7020
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtData 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   2745
      TabIndex        =   1
      Top             =   135
      Width           =   4095
   End
   Begin VB.ComboBox cboSort 
      Height          =   315
      Left            =   900
      Style           =   2  'Dropdown List
      TabIndex        =   4
      Top             =   135
      Width           =   1815
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   105
      TabIndex        =   2
      Top             =   5445
      Width           =   1230
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   5655
      TabIndex        =   3
      Top             =   5445
      Width           =   1230
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4740
      Left            =   120
      TabIndex        =   0
      Top             =   600
      Width           =   6750
      _ExtentX        =   11906
      _ExtentY        =   8361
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
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS628.frx":0000
      FormatStyle(2)  =   "frmEMSS628.frx":015C
      FormatStyle(3)  =   "frmEMSS628.frx":020C
      FormatStyle(4)  =   "frmEMSS628.frx":02C0
      FormatStyle(5)  =   "frmEMSS628.frx":0398
      FormatStyle(6)  =   "frmEMSS628.frx":0450
      ImageCount      =   0
      PrinterProperties=   "frmEMSS628.frx":0530
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "เรียง"
      Height          =   195
      Left            =   480
      TabIndex        =   5
      Top             =   195
      Width           =   345
   End
End
Attribute VB_Name = "frmEMSS628"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public mLogin As Boolean
Private mLock As clsLockUI
Private Const MODULENAME = "frmEMSS628"
Private Const FORM_TITLE = "ประเภทพัสดุทั้งหมด"
Private Const SCREEN_ID = "EMSS628"

Private Const CONST_COL_COUNT = 9
Private Const CONST_NO = 0
Private Const CONST_TYPE_CODE = 1
Private Const CONST_TYPE_NAME = 2
Private Const CONST_REMARK = 3
Private Const CONST_CREATE_USER = 4
Private Const CONST_CREATE_DATE = 5
Private Const CONST_UPDATE_USER = 6
Private Const CONST_UPDATE_DATE = 7
Private Const CONST_TYPE_ID = 8

Private mavarData() As Variant
Private m_lMousePointer As Long

Private mCGridEx As CGridEX
Private mCArray As CgrdArray

Private m_TypeID As String
Private m_TypeCode As String
Private m_TypeName As String

Private m_blnChoose As Boolean
Private m_blnFromLoad As Boolean

Private Const MODULE_NAME As String = "frmEMSS628"
'##################################################################################################
'### Property #### Property #### Property #### Property #### Property #### Property #### Property #
'##################################################################################################
Public Property Get TypeID() As String
   TypeID = m_TypeID
End Property

Public Property Get TypeCode() As String
   TypeCode = m_TypeCode
End Property

Public Property Get TypeName() As String
   TypeName = m_TypeName
End Property

Public Property Get Choose() As String
   Choose = m_blnChoose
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
   MyChooseClick = False
   If Not grdData.Rowcount > 0 Then GoTo BEFORE_EXIT
   With grdData
      m_TypeID = mCArray(.Row, CONST_TYPE_ID)
      m_TypeCode = mCArray(.Row, CONST_TYPE_CODE)
      m_TypeName = mCArray(.Row, CONST_TYPE_NAME)
   End With
   m_blnChoose = True
   MyChooseClick = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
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

'-------------------------------------------------------------------------------------------------
'                                           Combo_Event
'-------------------------------------------------------------------------------------------------
Private Sub cboSort_Click()
On Error GoTo ErrHandle
Dim errcode As Long
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If Not m_blnFromLoad Then
      If Not LoadData Then
         txtData.Text = ""
         mCArray.Clear
         mCGridEx.Rebind
         cboSort.SetFocus
      Else
         txtData.Text = ""
      End If
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboSort_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'-------------------------------------------------------------------------------------------------
'                                           Form_Event
'-------------------------------------------------------------------------------------------------
Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   Me.Caption = FORM_TITLE & " [" & SCREEN_ID & "]"
   m_blnFromLoad = True
   Call AddItem
   cboSort.listindex = 0
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray

   Call InitForm_Style(Me, True, True)
   Call InitGrid
   If Not LoadData Then
      txtData.Text = ""
      mCArray.Clear
      mCGridEx.Rebind
      GoTo BEFORE_EXIT
   Else
      m_blnFromLoad = False
   End If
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
   Set frmEMSS628 = Nothing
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

'------------------------------------------------------------------------------------------------
'                                           TextBox_Event
'------------------------------------------------------------------------------------------------

Private Sub txtData_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
Dim lCol As Long
Dim sDatasearch As String
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = 13 Then
   
      If cboSort.listindex = 0 Then
         lCol = CONST_TYPE_CODE
      ElseIf cboSort.listindex = 1 Then
         lCol = CONST_TYPE_NAME
      End If
      
      If Trim$(txtData.Text) <> "" Then
         grdData.Row = mCArray.FindPattern(lCol, txtData.Text)
         mLock.UnlockUI
         grdData.SetFocus
      Else
         grdData.Row = 1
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
         lCol = CONST_TYPE_CODE
      ElseIf cboSort.listindex = 1 Then
         lCol = CONST_TYPE_NAME
      End If
      
      
      grdData.Row = mCArray.FindPattern(lCol, sDatasearch)
      
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtData_KeyUp")
   Err.Raise gErrhandler.LastErrNo, "txtData_KeyUp", gErrhandler.LastErrMsg
End Sub


'##################################################################################################
'#####  Process Function  #####  Process Function  #####  Process Function  #####  Process Function
'##################################################################################################
Private Sub AddItem()
On Error GoTo ErrHandle
   
   cboSort.AddItem ("ตามรหัส")
   cboSort.ItemData(0) = 0
   cboSort.AddItem ("ตามประเภท")
   cboSort.ItemData(1) = 1
   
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
   Call Grid_Init_Default(grdData, False, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสประเภทพัสดุ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทพัสดุ", 7, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   
   m_TotalWidth = 12

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)


   Call mCArray.Init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , True)
   
   mCGridEx.ColumnFormat(CONST_NO + 1) = cfNone
   mCGridEx.ColumnFormat(CONST_TYPE_CODE + 1) = cfNone
   mCGridEx.ColumnFormat(CONST_TYPE_NAME + 1) = cfNone
   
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
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim sOption As Long
   
   If cboSort.listindex = 0 Then
      sOption = 1 'default
   Else
      sOption = 2
   End If
 
   LoadData = False
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", sOption) Then Call MsgBox("SASD AddVar Fail [SERVICE_OPTION]", vbExclamation, "Error"): GoTo BEFORE_EXIT
'    If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E6_LstPartType", pSASD, CALL_SERVICE_TIMEOUT)
'   If rcode <= 0 Then
'      Call MsgBox("SASD Call Service Error : " & gSASc.GetLastError, "Error")
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSASc, "E6_LstPartType", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   sData = gSASc.SASDGetValue(rcode, "RET_CODE")
   If val(sData) <> RET_OK Then
      sData = gSASc.SASDGetValue(rcode, "RET_MSG")
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbExclamation, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
   
   mCArray.Clear
   sData = gSASc.SASDGetValue(rcode, "ROWS")
   Rowcount = val(sData)

   ReDim pData(CONST_COL_COUNT - 1) As String

   For i = 0 To Rowcount - 1
      pData(CONST_NO) = i + 1
      pData(CONST_TYPE_CODE) = gSASc.SASDGetValue(rcode, "PART_TYPE_CODE" & "[" & i & "]")
      pData(CONST_TYPE_NAME) = gSASc.SASDGetValue(rcode, "PART_TYPE_NAME" & "[" & i & "]")
      pData(CONST_REMARK) = gSASc.SASDGetValue(rcode, "REMARK" & "[" & i & "]")
      pData(CONST_CREATE_USER) = gSASc.SASDGetValue(rcode, "CREATE_USER" & "[" & i & "]")
      pData(CONST_CREATE_DATE) = BCDate(gSASc.SASDGetValue(rcode, "CREATE_DATETIME" & "[" & i & "]"))
      pData(CONST_UPDATE_USER) = gSASc.SASDGetValue(rcode, "UPDATE_USER" & "[" & i & "]")
      pData(CONST_UPDATE_DATE) = BCDate(gSASc.SASDGetValue(rcode, "UPDATE_DATETIME" & "[" & i & "]"))
      pData(CONST_TYPE_ID) = gSASc.SASDGetValue(rcode, "PART_TYPE_ID" & "[" & i & "]")
      mCArray.Add pData
   Next i
'
   mCGridEx.Rebind
   LoadData = True

   If Not gSASc.SASDFree(pSASD) Then
      MsgBox "SASD Free Error : " & gSASc.GetLastError
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

