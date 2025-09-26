VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS411s 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหารหัสระบบ"
   ClientHeight    =   4935
   ClientLeft      =   5085
   ClientTop       =   4230
   ClientWidth     =   5775
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4935
   ScaleWidth      =   5775
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtSearch 
      Height          =   315
      Left            =   2220
      TabIndex        =   1
      Top             =   120
      Width           =   3465
   End
   Begin VB.ComboBox cboOrder 
      Height          =   315
      ItemData        =   "frmEMSS411s.frx":0000
      Left            =   600
      List            =   "frmEMSS411s.frx":000A
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   120
      Width           =   1575
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   300
      Left            =   4560
      TabIndex        =   4
      Top             =   4560
      Width           =   1100
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   300
      Left            =   120
      TabIndex        =   3
      Top             =   4560
      Width           =   1100
   End
   Begin GridEX20.GridEX grdData 
      Height          =   3975
      Left            =   120
      TabIndex        =   2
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
      Column(1)       =   "frmEMSS411s.frx":0026
      Column(2)       =   "frmEMSS411s.frx":014A
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS411s.frx":0252
      FormatStyle(2)  =   "frmEMSS411s.frx":03AE
      FormatStyle(3)  =   "frmEMSS411s.frx":045E
      FormatStyle(4)  =   "frmEMSS411s.frx":0512
      FormatStyle(5)  =   "frmEMSS411s.frx":05EA
      FormatStyle(6)  =   "frmEMSS411s.frx":06A2
      ImageCount      =   0
      PrinterProperties=   "frmEMSS411s.frx":0782
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "เรียง"
      Height          =   195
      Left            =   180
      TabIndex        =   5
      Top             =   180
      Width           =   375
   End
End
Attribute VB_Name = "frmEMSS411s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Private mID As String
Private mCode As String
Private mName As String

Private Const CONST_COL_COUNT = 3
Private Const CONST_EQS_CODE = 0
Private Const CONST_EQS_NAME = 1
Private Const CONST_EQS_ID = 2

Private mMP As Long

Private mEQ_SYSTEM_LEVEL As String

Private Const TITLE_NAME As String = "ค้นหารหัสระบบ"
Private Const MODULE_NAME As String = "frmEMSS411s"
Private mLock As clsLockUI

Private Sub cboOrder_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not ListEquipSystem Then
      GoTo BEFORE_EXIT
   End If
   Me.enabled = True
   txtSearch.SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboOrder_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   Me.Hide

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not SelectID Then
      GoTo BEFORE_EXIT
   End If
   Me.Hide
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSelect_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle

   Me.enabled = True
   txtSearch.SetFocus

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

   Set mLock = New clsLockUI
   Call mLock.init(Me)

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   mMP = Screen.MousePointer
   'Screen.MousePointer = vbDefault
   
   Me.Caption = TITLE_NAME & " [" & SCREENNO(MODULE_NAME) & "]"
   Call InitForm_Style(Me)
   Call InitGrid
   
   cboOrder.Clear
   cboOrder.AddItem "รหัสระบบ"
   cboOrder.AddItem "ส่วนหรือระบบ"
   cboOrder.listindex = 0
   
   If Not ListEquipSystem Then
      GoTo BEFORE_EXIT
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

Private Function ListEquipSystem() As Boolean
On Error GoTo ErrHandle
   
   Dim i As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim pData() As String
   Dim strOrderBy As String
   Dim pCount As Long

   ListEquipSystem = False
   
   strServiceName = "E4_LstEquipSystem"
   strOrderBy = cboOrder.listindex + 1
   
   mCArray.Clear
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "EQ_SYSTEM_LEVEL", mEQ_SYSTEM_LEVEL) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORDER_BY", strOrderBy) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "STATUS", "Y") Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_List(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   pCount = val(gSASc.SASDGetValue(lngSout, "RECORD_COUNT"))
   ReDim pData(CONST_COL_COUNT - 1) As String
   
   For i = 1 To pCount
   
      lngRow = i - 1
      
      pData(CONST_EQS_CODE) = SASDGetValue_Array(gSASc, lngSout, "EQ_SYSTEM_CODE", lngRow)
      pData(CONST_EQS_NAME) = SASDGetValue_Array(gSASc, lngSout, "EQ_SYSTEM_NAME", lngRow)
      
      pData(CONST_EQS_ID) = SASDGetValue_Array(gSASc, lngSout, "EQ_SYSTEM_ID", lngRow)
      
      If Not mCArray.Add(pData) Then
         GoTo BEFORE_EXIT
      End If
      
   Next i
   
   mCGridEx.Rebind
   
   ListEquipSystem = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ListEquipSystem")
   err.Raise gErrhandler.LastErrNo, "ListEquipSystem", gErrhandler.LastErrMsg
End Function

Private Sub InitGrid()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, False)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสระบบ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ส่วนหรือระบบ", 7, jgexAlignLeft)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ID", 0, jgexAlignCenter, jgexNoButton, , False)
   
   m_TotalWidth = 10

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)

   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set frmEMSS411s = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_DblClick()
On Error GoTo ErrHandle

   If Not SelectID Then
      GoTo BEFORE_EXIT
   End If
   Me.Hide

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle

   If KeyCode = 13 Then
      If Not SelectID Then
         GoTo BEFORE_EXIT
      End If
      Me.Hide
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

Private Sub txtSearch_Change()
On Error GoTo ErrHandle

   Call SetFocus_Grid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtSearch_Change")
   err.Raise gErrhandler.LastErrNo, "txtSearch_Change", gErrhandler.LastErrMsg
End Sub

Private Sub txtSearch_GotFocus()
On Error GoTo ErrHandle

   txtSearch.SelStart = 0
   txtSearch.SelLength = Len(txtSearch.Text)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtSearch_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function SetFocus_Grid()
On Error GoTo ErrHandle

   Dim strFind As String
   Dim lngResult As Long
   
   strFind = txtSearch.Text
   lngResult = mCArray.FindPattern(cboOrder.listindex, strFind)
   If lngResult > 0 Then
      grdData.row = lngResult
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFocus_Grid")
   err.Raise gErrhandler.LastErrNo, "SetFocus_Grid", gErrhandler.LastErrMsg
End Function

Private Function SelectID() As Boolean
On Error GoTo ErrHandle

   SelectID = False
   
   If grdData.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If

   mID = mCArray.data(grdData.RowIndex(grdData.row), CONST_EQS_ID)
   mCode = mCArray.data(grdData.RowIndex(grdData.row), CONST_EQS_CODE)
   mName = mCArray.data(grdData.RowIndex(grdData.row), CONST_EQS_NAME)
   
   SelectID = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectID")
   err.Raise gErrhandler.LastErrNo, "SelectID", gErrhandler.LastErrMsg
End Function

Public Property Get EQ_ID() As String
   EQ_ID = mID
End Property

Public Property Get EQ_Code() As String
   EQ_Code = mCode
End Property

Public Property Get EQ_Name() As String
   EQ_Name = mName
End Property

Private Sub txtSearch_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle

   If KeyAscii = 13 Then
      Me.enabled = True
      grdData.SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtSearch_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Public Property Let EQ_SYSTEM_LEVEL(ByVal pData As String)
On Error GoTo ErrHandle

   mEQ_SYSTEM_LEVEL = pData
   
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_EQ_SYSTEM_LEVEL")
   err.Raise gErrhandler.LastErrNo, "PropLet_EQ_SYSTEM_LEVEL", gErrhandler.LastErrMsg
End Property
