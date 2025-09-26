VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSSA04 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาประเภทวัสดุสำนักงาน"
   ClientHeight    =   5865
   ClientLeft      =   3495
   ClientTop       =   2895
   ClientWidth     =   7020
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5865
   ScaleWidth      =   7020
   StartUpPosition =   1  'CenterOwner
   Begin EMS.SmartTextBox txtMatTypeCode 
      Height          =   315
      Left            =   2790
      TabIndex        =   5
      Top             =   135
      Width           =   4065
      _ExtentX        =   7170
      _ExtentY        =   556
      BorderStyle     =   0
      BorderColor     =   0
      DisableForeColor=   0
      MaxLength       =   0
      ScrollBars      =   0
      TabOnEnter      =   0   'False
      Text            =   ""
      Id              =   ""
      FixLength       =   0
      BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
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
      Top             =   5415
      Width           =   1230
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   5655
      TabIndex        =   3
      Top             =   5415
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
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmEMSSA04.frx":0000
      FormatStyle(2)  =   "frmEMSSA04.frx":015C
      FormatStyle(3)  =   "frmEMSSA04.frx":020C
      FormatStyle(4)  =   "frmEMSSA04.frx":02C0
      FormatStyle(5)  =   "frmEMSSA04.frx":0398
      FormatStyle(6)  =   "frmEMSSA04.frx":0450
      FormatStyle(7)  =   "frmEMSSA04.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmEMSSA04.frx":0550
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "เรียง"
      Height          =   195
      Left            =   480
      TabIndex        =   1
      Top             =   195
      Width           =   345
   End
End
Attribute VB_Name = "frmEMSSA04"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME As String = "frmEMSSA04"
Private Const TITLE_NAME As String = "ค้นหาประเภทวัสดุสำนักงาน"
Private Const SCREEN_ID As String = "EMSSA04"

Private mCGridEX As CGridEX
Private mCArray As CgrdArray

Private Const CONST_ORDER_BY_NAME As String = "A"
Private Const CONST_ORDER_BY_CODE As String = "B"

Private Enum GCOL
   C_OFFICE_MAT_TYPE_ID = 0
   C_OFFICE_MAT_TYPE_CODE
   C_OFFICE_MAT_TYPE_NAME
   C_REMARK
   
   C_CREATE_USER
   C_CREATE_DATE
   C_UPDATE_USER
   C_UPDATE_DATE
   
   C_COUNT
End Enum

Private MainMode As Enum_ScrMode

Private mOrderOption As String

Private mSelected As Boolean
Private mMatTypeID As String
Private mMatTypeName As String
Private mMatTypeCode As String

Public Property Get P_MAT_TYPE_ID() As String
   P_MAT_TYPE_ID = mMatTypeID
End Property

Public Property Get P_MAT_TYPE_CODE() As String
   P_MAT_TYPE_CODE = mMatTypeCode
End Property

Public Property Get P_MAT_TYPE_NAME() As String
   P_MAT_TYPE_NAME = mMatTypeName
End Property

Public Property Get P_SELECTED() As Boolean
   P_SELECTED = mSelected
End Property

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, True, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ID", 1, jgexAlignCenter, , , False)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสประเภทวัสดุสำนักงาน", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทวัสดุสำนักงาน", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุ", 5, jgexAlignLeft)
   
   m_TotalWidth = 11

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(GCOL.C_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , True)
   
   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = False

BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
    Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function LoadData(Optional bShowMsg As Boolean) As Boolean
On Error GoTo ErrHandle
Dim lngSin As Long
Dim lngSout As Long
Dim pData() As String
Dim RowCount As Integer
Dim i As Integer
Dim cls As clsPipeData

Dim sOrderOption As String
Dim sServiceName As String

LoadData = False

   mCArray.Clear
   mCGridEX.Rebind

   sServiceName = "E10_LstOfficeMatType"
   sOrderOption = cboSort.listindex + 1

   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "ORDER_OPTION", sOrderOption) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT

   RowCount = val(SASDGetValue(gSaSc, lngSout, ROW_COUNT))
   
   Set cls = New clsPipeData
   ReDim pData(GCOL.C_COUNT) As String
   
   With cls
   
      Call .init(gSaSc, ColumnPipe, RowCount, GCOL.C_COUNT, lngSout)
      
      Call .SetValue(GCOL.C_OFFICE_MAT_TYPE_ID, "OFFICE_MAT_TYPE_ID")
      Call .SetValue(GCOL.C_OFFICE_MAT_TYPE_CODE, "OFFICE_MAT_TYPE_CODE")
      Call .SetValue(GCOL.C_OFFICE_MAT_TYPE_NAME, "OFFICE_MAT_TYPE_NAME")
      Call .SetValue(GCOL.C_REMARK, "REMARK")
      Call .SetValue(GCOL.C_CREATE_USER, "CREATE_USER")
      Call .SetValue(GCOL.C_CREATE_DATE, "CREATE_DATETIME")
      Call .SetValue(GCOL.C_UPDATE_USER, "UPDATE_USER")
      Call .SetValue(GCOL.C_UPDATE_DATE, "UPDATE_DATETIME")

      For i = 0 To RowCount - 1
      
         pData(GCOL.C_OFFICE_MAT_TYPE_ID) = .GetValue(GCOL.C_OFFICE_MAT_TYPE_ID)
         pData(GCOL.C_OFFICE_MAT_TYPE_CODE) = .GetValue(GCOL.C_OFFICE_MAT_TYPE_CODE)
         pData(GCOL.C_OFFICE_MAT_TYPE_NAME) = .GetValue(GCOL.C_OFFICE_MAT_TYPE_NAME)
         pData(GCOL.C_REMARK) = .GetValue(GCOL.C_REMARK)
         pData(GCOL.C_CREATE_USER) = .GetValue(GCOL.C_CREATE_USER)
         pData(GCOL.C_CREATE_DATE) = ThaiDate(.GetValue(GCOL.C_CREATE_DATE))
         pData(GCOL.C_UPDATE_USER) = .GetValue(GCOL.C_UPDATE_USER)
         pData(GCOL.C_UPDATE_DATE) = ThaiDate(.GetValue(GCOL.C_UPDATE_DATE))

         mCArray.Add pData
      
      Next i
   
   End With
   
   mCGridEX.Rebind

LoadData = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub InitCtrlProperty()
On Error GoTo ErrHandle
Dim i As Integer

   Call SetCtrlProperty(cboSort, i)
   Call SetSmartTextBoxProperty(txtMatTypeCode, i, , , 2)
   
   Call SetCtrlProperty(grdData, i)
   
   Call SetCtrlProperty(cmdChoose, i)
   Call SetCtrlProperty(cmdClose, i)
   
   cboSort.Clear
   cboSort.AddItem "ตามรหัสประเภท"
   cboSort.AddItem "ตามชื่อประเภท"
   cboSort.listindex = 0

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCtrlProperty")
   Err.Raise gErrhandler.LastErrNo, "InitCtrlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode(ScrMode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case ScrMode
      Case Initial
         grdData.Enabled = False
         cmdChoose.Enabled = False
      Case Ready
         grdData.Enabled = True
         cmdChoose.Enabled = True
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub OnCboSortClick()
On Error GoTo ErrHandle

Dim TempTypeCodeIndex As Integer

   TempTypeCodeIndex = txtMatTypeCode.TabIndex

   If Not LoadData(False) Then GoTo BEFORE_EXIT
   
   txtMatTypeCode.Text = ""
   
   If cboSort.listindex = 0 Then
      mOrderOption = CONST_ORDER_BY_CODE
      Call SetSmartTextBoxProperty(txtMatTypeCode, TempTypeCodeIndex, , , gMaxLengthEQTypeCode)
   ElseIf cboSort.listindex = 1 Then
      mOrderOption = CONST_ORDER_BY_NAME
      Call SetSmartTextBoxProperty(txtMatTypeCode, TempTypeCodeIndex, , , gMaxLengthDocNo)
   End If
   
   MainMode = Ready
   Call SetLocalMode(MainMode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnCboSortClick")
   Err.Raise gErrhandler.LastErrNo, "OnCboSortClick", gErrhandler.LastErrMsg
End Sub

Private Sub cboSort_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call OnCboSortClick

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboSort_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboSort_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call OnCboSortClick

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

Private Sub cmdChoose_Click()
On Error GoTo ErrHandle

   Call SelectData
   Call DoExit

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

   Call DoExit

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   
   Me.tag = SCREEN_ID
   Me.Caption = SetFormCaption(TITLE_NAME, SCREEN_ID)
   
   Call InitForm_Style(Me, True, True)
   Call InitGrid
   Call InitCtrlProperty
   
   Call LoadData(False)
   
   mOrderOption = CONST_ORDER_BY_CODE
   
   MainMode = Ready
   Call SetLocalMode(MainMode)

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

   Set mCArray = Nothing
   Set mCGridEX = Nothing
   Set mLock = Nothing
   Set frmEMSSA04 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SelectData()
On Error GoTo ErrHandle

   If grdData.Row = 0 Then GoTo BEFORE_EXIT
   
   mSelected = True
   
   mMatTypeID = mCArray(grdData.Row, GCOL.C_OFFICE_MAT_TYPE_ID)
   mMatTypeCode = mCArray(grdData.Row, GCOL.C_OFFICE_MAT_TYPE_CODE)
   mMatTypeName = mCArray(grdData.Row, GCOL.C_OFFICE_MAT_TYPE_NAME)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectData")
   Err.Raise gErrhandler.LastErrNo, "SelectData", gErrhandler.LastErrMsg
End Sub

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub grdData_DblClick()
On Error GoTo ErrHandle

   Call SelectData
   Call DoExit

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMatTypeCode_Change()
On Error GoTo ErrHandle
   
   If mOrderOption = CONST_ORDER_BY_NAME Then
      grdData.Row = mCArray.FindPattern(GCOL.C_OFFICE_MAT_TYPE_NAME, Trim$(txtMatTypeCode.Text))
   ElseIf mOrderOption = CONST_ORDER_BY_CODE Then
      grdData.Row = mCArray.FindPattern(GCOL.C_OFFICE_MAT_TYPE_CODE, Trim$(txtMatTypeCode.Text))
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMatTypeCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
