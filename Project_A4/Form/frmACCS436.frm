VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS436 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหายี่ห้อครุภัณฑ์"
   ClientHeight    =   4830
   ClientLeft      =   1110
   ClientTop       =   4140
   ClientWidth     =   7035
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4830
   ScaleWidth      =   7035
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox cboUseFlag 
      Height          =   315
      Left            =   4320
      Style           =   2  'Dropdown List
      TabIndex        =   8
      Top             =   90
      Width           =   1755
   End
   Begin VB.TextBox txtData 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   1680
      TabIndex        =   0
      Top             =   480
      Width           =   4425
   End
   Begin VB.ComboBox cboSort 
      Height          =   315
      Left            =   1680
      Style           =   2  'Dropdown List
      TabIndex        =   4
      Top             =   90
      Width           =   1755
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   120
      TabIndex        =   2
      Top             =   4320
      Width           =   1230
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   5685
      TabIndex        =   3
      Top             =   4320
      Width           =   1230
   End
   Begin GridEX20.GridEX grdData 
      Height          =   3345
      Left            =   120
      TabIndex        =   1
      Top             =   855
      Width           =   6795
      _ExtentX        =   11986
      _ExtentY        =   5900
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      TabKeyBehavior  =   1
      HideSelection   =   2
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      AllowColumnDrag =   0   'False
      AllowEdit       =   0   'False
      BorderStyle     =   2
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmACCS436.frx":0000
      FormatStyle(2)  =   "frmACCS436.frx":015C
      FormatStyle(3)  =   "frmACCS436.frx":020C
      FormatStyle(4)  =   "frmACCS436.frx":02C0
      FormatStyle(5)  =   "frmACCS436.frx":0398
      FormatStyle(6)  =   "frmACCS436.frx":0450
      ImageCount      =   0
      PrinterProperties=   "frmACCS436.frx":0530
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "สถานะ"
      Height          =   195
      Left            =   3720
      TabIndex        =   7
      Top             =   150
      Width           =   465
   End
   Begin VB.Label Label2 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "ชื่อยี่ห้อครุภัณฑ์"
      Height          =   195
      Left            =   525
      TabIndex        =   6
      Top             =   540
      Width           =   1050
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "เรียง"
      Height          =   195
      Left            =   1230
      TabIndex        =   5
      Top             =   150
      Width           =   345
   End
End
Attribute VB_Name = "frmACCS436"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public mLogin As Boolean
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS436"
Private Const FORM_TITLE = "ยี่ห้อครุภัณฑ์"
Private Const SCREEN_ID = "ACCS436"

Private Enum CGRID_MAKE
   COL_SEQ
   COL_OFF_EQ_CODE
   COL_OFF_EQ_NAME
   COL_USE_FLAG
   COL_REMARK
   
   'hide
   
   COL_OFF_EQ_ID
   COL_CREATE_USER
   COL_CREATE_DATETIME
   COL_UPDATE_USER
   COL_UPDATE_DATETIME
   COL_COUNT1
End Enum

Private sOrder As String
Private sUseFlag As String

Private m_lMousePointer As Long

Private mCGridEx As CGridEX
Private mCArray As CgrdArray

Private sDataGroup As String

Private m_OffMakeID As String
Private m_OffMakeCode As String
Private m_OffMakeName As String

Private m_blnChoose As Boolean

'##################################################################################################
'### Property #### Property #### Property #### Property #### Property #### Property #### Property #
'##################################################################################################
Public Property Let DataGroup(value As String)
    sDataGroup = value
End Property

Property Get OffMakeID() As String
   OffMakeID = m_OffMakeID
End Property

Property Get OffMakeCode() As String
   OffMakeCode = m_OffMakeCode
End Property

Property Get OffMakeName() As String
   OffMakeName = m_OffMakeName
End Property

Public Property Get Choose() As Boolean
   Choose = m_blnChoose
End Property
'#################################################################################################
'##########  InterFace  ##########  InterFace  ##########  InterFace  ###########  InterFace  ####
'#################################################################################################
'-------------------------------------------------------------------------------------------------
'                                           Command_Button_Event
'-------------------------------------------------------------------------------------------------

Private Sub cboSort_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If grdData.rowCount = 0 Then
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
   If grdData.ItemCount < 1 Then
      cmdChoose.Enabled = False
   Else
      cmdChoose.Enabled = True
   End If
   If Not mLock Is Nothing Then mLock.UnlockUI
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



Private Sub cboUseFlag_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If grdData.rowCount = 0 Then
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
   If grdData.ItemCount < 1 Then
      cmdChoose.Enabled = False
   Else
      cmdChoose.Enabled = True
   End If
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboUseFlag_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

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
   If Not grdData.rowCount > 0 Then GoTo BEFORE_EXIT
   With grdData
      m_OffMakeID = mCArray(.row, CGRID_MAKE.COL_OFF_EQ_ID)
      m_OffMakeCode = mCArray(.row, CGRID_MAKE.COL_OFF_EQ_CODE)
      m_OffMakeName = mCArray(.row, CGRID_MAKE.COL_OFF_EQ_NAME)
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


'------------------------------------------------------------------------------------------------
'                                           Form_Event
'------------------------------------------------------------------------------------------------
Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Me.Caption = FORM_TITLE & " [" & SCREEN_ID & "]"
   Call AddItem
   Call InitForm_Style(Me, True, True)
   Call InitGrid
   cboSort.listindex = 0 'Even cboSort_click 'Call LoadData
   cboUseFlag.listindex = 0
   Call LoadData
   
   If grdData.ItemCount < 1 Then
      cmdChoose.Enabled = False
   Else
      cmdChoose.Enabled = True
   End If
   
   m_lMousePointer = Screen.MousePointer
   Screen.MousePointer = vbDefault

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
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
   Set frmACCS436 = Nothing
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

   If KeyCode = 13 Then
      If MyChooseClick Then
         Me.Hide
      End If
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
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

Private Sub txtData_GotFocus()
On Error GoTo ErrHandle
   If txtData.Text <> "" Then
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
Private Sub txtData_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
Dim lCol As Long
Dim sDatasearch As String
   
   If KeyCode <> 13 Then

      sDatasearch = txtData.Text

      If cboSort.listindex = 0 Then
         lCol = CGRID_MAKE.COL_OFF_EQ_CODE
      ElseIf cboSort.listindex = 1 Then
         lCol = CGRID_MAKE.COL_OFF_EQ_NAME
      End If

      grdData.row = mCArray.FindPattern(lCol, sDatasearch)

   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtData_KeyUp")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtData_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle

   Dim lCol As Long
   Dim sDatasearch As String

   If KeyCode = 13 Then

      If cboSort.listindex = 0 Then
         lCol = CGRID_MAKE.COL_OFF_EQ_CODE
      ElseIf cboSort.listindex = 1 Then
         lCol = CGRID_MAKE.COL_OFF_EQ_NAME
      End If

      If Trim$(txtData.Text) <> "" Then
         grdData.row = mCArray.FindPattern(lCol, txtData.Text)
         Me.Enabled = True
         If grdData.Enabled Then
            grdData.SetFocus
         End If
      Else
         grdData.row = 1
         Me.Enabled = True
         If grdData.Enabled Then
            grdData.SetFocus
         End If
      End If
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtData_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


'##################################################################################################
'#####  Process Function  #####  Process Function  #####  Process Function  #####  Process Function
'##################################################################################################
Private Sub AddItem()
On Error GoTo ErrHandle

   cboSort.AddItem ("ตามรหัส")
   cboSort.AddItem ("ตามรายชื่อ")

   cboUseFlag.AddItem ("ใช้งาน")
   cboUseFlag.AddItem ("ไม่ใช้งาน")
   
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

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสยี่ห้อครุภัณฑ์", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อยี่ห้อครุภัณฑ์", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุ", 4, jgexAlignLeft)
   m_TotalWidth = 10

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)

   Call mCArray.init(CGRID_MAKE.COL_COUNT1)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   Call mCGridEx.Rebind

   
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
Dim rowCount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim cls As clsPipeData
   
   LoadData = False
   
   If Not ValidateServiceOption Then
      GoTo BEFORE_EXIT
   End If
   
   mCArray.Clear
   mCGridEx.Rebind
   pSASD = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORDER_BY", sOrder) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USE_FLAG", sUseFlag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DATA_GROUP", sDataGroup) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "A4_LstOffEqMake", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Get(gSaSc, rcode) Then
      GoTo BEFORE_EXIT
   End If

   sData = gSaSc.SASDGetValue(rcode, "ROW_COUNT")
   rowCount = val(sData)
   Set cls = New clsPipeData
   ReDim pData(CGRID_MAKE.COL_COUNT1) As String
   
   With cls
      If Not .init(gSaSc, ColumnPipe, rowCount, CGRID_MAKE.COL_COUNT1, rcode) Then
         GoTo BEFORE_EXIT
      End If
      
      Call .SetValue(CGRID_MAKE.COL_OFF_EQ_ID, "OFF_EQ_MAKE_ID")
      Call .SetValue(CGRID_MAKE.COL_OFF_EQ_CODE, "OFF_EQ_MAKE_CODE")
      Call .SetValue(CGRID_MAKE.COL_OFF_EQ_NAME, "OFF_EQ_MAKE_NAME")
      Call .SetValue(CGRID_MAKE.COL_USE_FLAG, "USE_FLAG")
      Call .SetValue(CGRID_MAKE.COL_REMARK, "REMARK")
      Call .SetValue(CGRID_MAKE.COL_CREATE_DATETIME, "CREATE_DATETIME")
      Call .SetValue(CGRID_MAKE.COL_CREATE_USER, "CREATE_USER")
      Call .SetValue(CGRID_MAKE.COL_UPDATE_DATETIME, "UPDATE_DATETIME")
      Call .SetValue(CGRID_MAKE.COL_UPDATE_USER, "UPDATE_USER")
      
      For i = 1 To rowCount
         pData(CGRID_MAKE.COL_SEQ) = Format_Number(i, 0)
         pData(CGRID_MAKE.COL_OFF_EQ_ID) = .GetValue(CGRID_MAKE.COL_OFF_EQ_ID)
         pData(CGRID_MAKE.COL_OFF_EQ_CODE) = .GetValue(CGRID_MAKE.COL_OFF_EQ_CODE)
         pData(CGRID_MAKE.COL_OFF_EQ_NAME) = .GetValue(CGRID_MAKE.COL_OFF_EQ_NAME)
         pData(CGRID_MAKE.COL_USE_FLAG) = IIf(.GetValue(CGRID_MAKE.COL_USE_FLAG) = "Y", "ใช้งาน", "ไม่ใช้งาน")
         pData(CGRID_MAKE.COL_REMARK) = .GetValue(CGRID_MAKE.COL_REMARK)
         pData(CGRID_MAKE.COL_CREATE_DATETIME) = ThaiDate(.GetValue(CGRID_MAKE.COL_CREATE_DATETIME))
         pData(CGRID_MAKE.COL_CREATE_USER) = .GetValue(CGRID_MAKE.COL_CREATE_USER)
         pData(CGRID_MAKE.COL_UPDATE_DATETIME) = ThaiDate(.GetValue(CGRID_MAKE.COL_UPDATE_DATETIME))
         pData(CGRID_MAKE.COL_UPDATE_USER) = .GetValue(CGRID_MAKE.COL_UPDATE_USER)
         mCArray.Add pData
      Next i
      
   End With
   
   mCGridEx.Rebind
   
   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function ValidateServiceOption() As Boolean
On Error GoTo ErrHandle

   ValidateServiceOption = False

   If cboSort.listindex = 0 Then
      sOrder = "" 'default
   Else
      sOrder = "N"
   End If
   
   If cboUseFlag.listindex = 0 Then
      sUseFlag = "Y" 'default
   Else
      sUseFlag = "N"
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
