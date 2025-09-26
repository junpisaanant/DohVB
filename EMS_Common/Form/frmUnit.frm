VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmUnit 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาหน่วยนับทั้งหมด"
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
   Begin VB.TextBox txtData 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   2475
      TabIndex        =   0
      Top             =   90
      Width           =   4425
   End
   Begin VB.ComboBox cboSort 
      Height          =   315
      Left            =   690
      Style           =   2  'Dropdown List
      TabIndex        =   4
      Top             =   90
      Width           =   1755
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   240
      TabIndex        =   2
      Top             =   4320
      Width           =   1230
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   5520
      TabIndex        =   3
      Top             =   4320
      Width           =   1230
   End
   Begin GridEX20.GridEX grdData 
      Height          =   3705
      Left            =   120
      TabIndex        =   1
      Top             =   495
      Width           =   6795
      _ExtentX        =   11986
      _ExtentY        =   6535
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
      FormatStyle(1)  =   "frmUnit.frx":0000
      FormatStyle(2)  =   "frmUnit.frx":015C
      FormatStyle(3)  =   "frmUnit.frx":020C
      FormatStyle(4)  =   "frmUnit.frx":02C0
      FormatStyle(5)  =   "frmUnit.frx":0398
      FormatStyle(6)  =   "frmUnit.frx":0450
      ImageCount      =   0
      PrinterProperties=   "frmUnit.frx":0530
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "เรียง"
      Height          =   195
      Left            =   210
      TabIndex        =   5
      Top             =   150
      Width           =   345
   End
End
Attribute VB_Name = "frmUnit"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public mLogin As Boolean
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmUnit"
Private Const FORM_TITLE = "หน่วยนับทั้งหมด"
Private Const SCREEN_ID = "UNIT"
Private Const CONST_COL_COUNT = 10
Private Const CONST_NO = 0
Private Const CONST_UNIT_CODE = 1
Private Const CONST_UNIT_SNAME = 2
Private Const CONST_UNIT_LNAME = 3
Private Const CONST_REMARK = 4
Private Const CONST_CREATE_USER = 5
Private Const CONST_CREATE_DATE = 6
Private Const CONST_UPDATE_USER = 7
Private Const CONST_UPDATE_DATE = 8
Private Const CONST_UNIT_ID = 9

Private sOption As String

Private m_lMousePointer As Long

Private mCGridEX As CGridEX
Private mCArray As CgrdArray

Private m_UnitID As String
Private m_UnitCode As String
Private m_UnitName As String

Private m_blnChoose As Boolean
'##################################################################################################
'### Property #### Property #### Property #### Property #### Property #### Property #### Property #
'##################################################################################################
Property Get UnitID() As String
   UnitID = m_UnitID
End Property

Property Get UnitCode() As String
   UnitCode = m_UnitCode
End Property

Property Get UnitName() As String
   UnitName = m_UnitName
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
   If Not txtData.enabled Then
      txtData.enabled = True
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
      m_UnitID = mCArray(.row, CONST_UNIT_ID)
      m_UnitCode = mCArray(.row, CONST_UNIT_CODE)
      m_UnitName = mCArray(.row, CONST_UNIT_SNAME)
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
   Me.Caption = FORM_TITLE & " [" & SCREEN_ID & "]"
   Call AddItem
   Call InitForm_Style(Me, True, True)
   Call InitGrid
   cboSort.listindex = 1 'Even cboSort_click 'Call LoadData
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
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set frmUnit = Nothing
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
         lCol = CONST_UNIT_CODE
      ElseIf cboSort.listindex = 1 Then
         lCol = CONST_UNIT_SNAME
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
         lCol = CONST_UNIT_CODE
      ElseIf cboSort.listindex = 1 Then
         lCol = CONST_UNIT_SNAME
      End If

      If Trim$(txtData.Text) <> "" Then
         grdData.row = mCArray.FindPattern(lCol, txtData.Text)
         Me.enabled = True
         If grdData.enabled Then
            grdData.SetFocus
         End If
      Else
         grdData.row = 1
         Me.enabled = True
         If grdData.enabled Then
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
   cboSort.ItemData(0) = 0
   cboSort.AddItem ("ตามรายชื่อ")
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
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray
   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสหน่วยนับ", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "คำย่อหน่วยนับ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อหน่วยนับ", 4, jgexAlignLeft)
   m_TotalWidth = 10

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)


   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)
   Call mCGridEX.Rebind
   mCGridEX.ColumnFormat(CONST_NO + 1) = cfNone
   mCGridEX.ColumnFormat(CONST_UNIT_CODE + 1) = cfNone
   mCGridEX.ColumnFormat(CONST_UNIT_SNAME + 1) = cfNone
   mCGridEX.ColumnFormat(CONST_UNIT_LNAME + 1) = cfNone
   
   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
   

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
Dim cls As clsPipeData
   
   LoadData = False
   
   If Not ValidateServiceOption Then
      GoTo BEFORE_EXIT
   End If
   
   mCArray.Clear
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", sOption) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSaSc, "A4_LstUnit", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Get(gSaSc, rcode) Then
      GoTo BEFORE_EXIT
   End If

   sData = gSaSc.SASDGetValue(rcode, "ROW_COUNT")
   Rowcount = val(sData)
   Set cls = New clsPipeData
   ReDim pData(CONST_COL_COUNT - 1) As String
   
   With cls
      If Not .init(gSaSc, ColumnPipe, Rowcount, CONST_COL_COUNT, rcode) Then
         GoTo BEFORE_EXIT
      End If
      
      Call .SetValue(CONST_UNIT_ID, "UNIT_ID")
      Call .SetValue(CONST_UNIT_CODE, "UNIT_CODE")
      Call .SetValue(CONST_UNIT_LNAME, "UNIT_NAME")
      Call .SetValue(CONST_UNIT_SNAME, "UNIT_SHORT_NAME")
      Call .SetValue(CONST_REMARK, "REMARK")
      Call .SetValue(CONST_CREATE_USER, "CREATE_USER")
      Call .SetValue(CONST_CREATE_DATE, "CREATE_DATETIME")
      Call .SetValue(CONST_UPDATE_USER, "UPDATE_USER")
      Call .SetValue(CONST_UPDATE_DATE, "UPDATE_DATETIME")
      
      For i = 1 To Rowcount
         pData(CONST_NO) = i
         pData(CONST_UNIT_CODE) = .GetValue(CONST_UNIT_CODE)
         pData(CONST_UNIT_SNAME) = .GetValue(CONST_UNIT_SNAME)
         pData(CONST_UNIT_LNAME) = .GetValue(CONST_UNIT_LNAME)
         pData(CONST_REMARK) = .GetValue(CONST_REMARK)
         pData(CONST_CREATE_USER) = .GetValue(CONST_CREATE_USER)
         pData(CONST_CREATE_DATE) = ThaiDate(.GetValue(CONST_CREATE_DATE))
         pData(CONST_UPDATE_USER) = .GetValue(CONST_UPDATE_USER)
         pData(CONST_UPDATE_DATE) = ThaiDate(.GetValue(CONST_UPDATE_DATE))
         pData(CONST_UNIT_ID) = .GetValue(CONST_UNIT_ID)
         mCArray.Add pData
      Next i
      
   End With
   
   mCGridEX.Rebind
   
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
      sOption = 1 'default
   Else
      sOption = 2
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
