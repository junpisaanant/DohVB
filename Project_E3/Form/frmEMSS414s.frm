VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS414s 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหารูปแบบค่าถ่วงน้ำหนัก"
   ClientHeight    =   4935
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5775
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4935
   ScaleWidth      =   5775
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtModel_Name 
      Height          =   315
      Left            =   2820
      TabIndex        =   5
      Top             =   120
      Width           =   2775
   End
   Begin VB.ComboBox cboModel_Order 
      Height          =   315
      ItemData        =   "frmEMSS414s.frx":0000
      Left            =   600
      List            =   "frmEMSS414s.frx":000A
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   120
      Width           =   2055
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   300
      Left            =   4560
      TabIndex        =   2
      Top             =   4560
      Width           =   1100
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   300
      Left            =   120
      TabIndex        =   1
      Top             =   4560
      Width           =   1100
   End
   Begin GridEX20.GridEX grdData 
      Height          =   3975
      Left            =   120
      TabIndex        =   0
      Top             =   480
      Width           =   5565
      _ExtentX        =   9816
      _ExtentY        =   7011
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      MethodHoldFields=   -1  'True
      AllowColumnDrag =   0   'False
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "frmEMSS414s.frx":003C
      Column(2)       =   "frmEMSS414s.frx":0174
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS414s.frx":0294
      FormatStyle(2)  =   "frmEMSS414s.frx":03F0
      FormatStyle(3)  =   "frmEMSS414s.frx":04A0
      FormatStyle(4)  =   "frmEMSS414s.frx":0554
      FormatStyle(5)  =   "frmEMSS414s.frx":062C
      FormatStyle(6)  =   "frmEMSS414s.frx":06E4
      ImageCount      =   0
      PrinterProperties=   "frmEMSS414s.frx":07C4
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "เรียง"
      Height          =   195
      Left            =   180
      TabIndex        =   4
      Top             =   180
      Width           =   375
   End
End
Attribute VB_Name = "frmEMSS414s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Const CONST_COL_COUNT = 4
Private Const CONST_MODEL_WEIGHT_ID = 0
Private Const CONST_SP_ID = 1
Private Const CONST_MODEL_CODE = 2
Private Const CONST_MODEL_NAME = 3

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS414s"
Private Const SCREEN_ID = "EMSS414"
Private Const TITLE_NAME = "ค้นหารูปแบบค่าถ่วงน้ำหนัก"

Private mGridEX As CGridEX
Private mArray As CgrdArray

Private m_Cancel As Boolean
Private mModel_code As String

Public Property Get SelectCancel() As Boolean
On Error GoTo ErrHandle

        SelectCancel = m_Cancel
        
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_SelectCancel")
   err.Raise gErrhandler.LastErrNo, "PropGet_SelectCancel", gErrhandler.LastErrMsg
End Property

Public Property Get MODEL_CODE() As String
On Error GoTo ErrHandle

   MODEL_CODE = mModel_code

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_MODEL_CODE")
   err.Raise gErrhandler.LastErrNo, "PropGet_MODEL_CODE", gErrhandler.LastErrMsg
End Property

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   m_Cancel = True
   Unload Me

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle

   If mArray.ItemCount <> 0 Then
      mModel_code = mArray.data(grdData.RowIndex(grdData.row), CONST_MODEL_CODE)
      m_Cancel = False
      Unload Me
   Else
      Call GetResMsg(ERR_CODE_NO_DATA, , , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      cboModel_Order.SetFocus
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSelect_Click")
   err.Raise gErrhandler.LastErrNo, "cmdSelect_Click", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle

   mLock.UnlockUI
   txtModel_Name.SetFocus
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   err.Raise gErrhandler.LastErrNo, "Form_Activate", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
Dim Errcode As Long
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Me.Caption = TITLE_NAME & space(1) & "[" & SCREEN_ID & "]"
   Call InitForm_Style(Me, True, True, True)
   Call CenterForm(Me)
   m_Cancel = True
   Set mGridEX = New CGridEX
   Set mArray = New CgrdArray
   Call InitGrid
   cboModel_Order.listindex = 0
   If Not LoadData Then
      txtModel_Name.Text = ""
      mArray.Clear
      mGridEX.Rebind
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   Screen.MousePointer = vbDefault
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Screen.MousePointer = vbDefault
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ID รูปแบบค่าถ่วงน้ำหนักสภาพ", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสชนิดเครื่องจักรกล", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสรูปแบบค่าถ่วงน้ำหนัก", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อรูปแบบค่าถ่วงน้ำหนัก", 5, jgexAlignLeft)

   m_TotalWidth = 8
      
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 600)
   
   Call mArray.init(CONST_COL_COUNT)
   Call mGridEX.InitObject(grdData, mArray, , False)
   
   mGridEX.ColumnFormat(CONST_MODEL_WEIGHT_ID + 1) = cfNone
   mGridEX.ColumnFormat(CONST_SP_ID + 1) = cfNone
   mGridEX.ColumnFormat(CONST_MODEL_CODE + 1) = cfNone
   mGridEX.ColumnFormat(CONST_MODEL_NAME + 1) = cfNone

   mGridEX.AutoSortColumn = False
   mGridEX.NotColumnResize = True
   
   grdData.ColumnAutoResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function LoadData() As Boolean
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

If cboModel_Order.listindex = 0 Then
   sOption = 1
ElseIf cboModel_Order.listindex = 1 Then
   sOption = 2
End If

LoadData = False

   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", sOption) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, "E4_LstModelWeight", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If rcode <= 0 Then
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If

   'Check data
   sData = gSASc.SASDGetValue(rcode, "RET_CODE")

   If val(sData) <> RET_OK Then
      sData = gSASc.SASDGetValue(rcode, "RET_MSG")
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   Else
      'Output Data
      mArray.Clear
      sData = gSASc.SASDGetValue(rcode, "ROW_COUNT")
      RowCount = val(sData)
      For i = 0 To RowCount - 1
         pData(0) = gSASc.SASDGetValue(rcode, "MODEL_WEIGHT_ID" & "[" & i & "]")
         pData(1) = gSASc.SASDGetValue(rcode, "SP_ID" & "[" & i & "]")
         pData(2) = gSASc.SASDGetValue(rcode, "MODEL_CODE" & "[" & i & "]")
         pData(3) = gSASc.SASDGetValue(rcode, "MODEL_NAME" & "[" & i & "]")

         mArray.Add pData
      Next i
      mGridEX.Rebind
   End If

   LoadData = True

   Call gSASc.SASDFree(pSASD)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub cboModel_Order_Click()
On Error GoTo ErrHandle
Dim Errcode As Long
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not LoadData Then
      txtModel_Name.Text = ""
      mArray.Clear
      mGridEX.Rebind
      mLock.UnlockUI
      txtModel_Name.SetFocus
   Else
      txtModel_Name.Text = ""
      mLock.UnlockUI
      txtModel_Name.SetFocus
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboModel_Order_Click")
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
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Sub txtModel_Name_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
Dim lCol As Long
Dim sDatasearch As String
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If mArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   
   If KeyCode <> 13 Then
      sDatasearch = Trim$(txtModel_Name.Text)
      If cboModel_Order.listindex = 0 Then
         lCol = 2
      ElseIf cboModel_Order.listindex = 1 Then
         lCol = 3
      End If
      grdData.row = mArray.FindPattern(lCol, sDatasearch)
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtModel_Name_KeyUp")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_DblClick()
On Error GoTo ErrHandle
   
   If mArray.ItemCount <> 0 Then
      mModel_code = mArray.data(grdData.RowIndex(grdData.row), CONST_MODEL_CODE)
      m_Cancel = False
      Unload Me
   Else
      Call GetResMsg(ERR_CODE_NO_DATA, , , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      cboModel_Order.SetFocus
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
   err.Raise gErrhandler.LastErrNo, "grdData_DblClick", gErrhandler.LastErrMsg
End Sub

Private Sub grdData_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle

   If KeyCode <> 13 Then
      GoTo BEFORE_EXIT
   End If
   If mArray.ItemCount <> 0 Then
      mModel_code = mArray.data(grdData.RowIndex(grdData.row), CONST_MODEL_CODE)
      m_Cancel = False
      Unload Me
   Else
      Call GetResMsg(ERR_CODE_NO_DATA, , , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      cboModel_Order.SetFocus
      GoTo BEFORE_EXIT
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
