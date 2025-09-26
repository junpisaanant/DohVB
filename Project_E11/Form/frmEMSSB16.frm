VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSSB16 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   5745
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   8235
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5745
   ScaleWidth      =   8235
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   7020
      TabIndex        =   1
      Top             =   5340
      Width           =   1215
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   30
      TabIndex        =   0
      Top             =   5340
      Width           =   1215
   End
   Begin GridEX20.GridEX grdData 
      Height          =   5325
      Left            =   0
      TabIndex        =   2
      TabStop         =   0   'False
      Top             =   0
      Width           =   8235
      _ExtentX        =   14526
      _ExtentY        =   9393
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      MultiSelect     =   -1  'True
      HeaderStyle     =   2
      MethodHoldFields=   -1  'True
      BorderStyle     =   3
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp7        =   0
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmEMSSB16.frx":0000
      FormatStyle(2)  =   "frmEMSSB16.frx":015C
      FormatStyle(3)  =   "frmEMSSB16.frx":020C
      FormatStyle(4)  =   "frmEMSSB16.frx":02C0
      FormatStyle(5)  =   "frmEMSSB16.frx":0398
      FormatStyle(6)  =   "frmEMSSB16.frx":0450
      FormatStyle(7)  =   "frmEMSSB16.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmEMSSB16.frx":0550
   End
End
Attribute VB_Name = "frmEMSSB16"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmEMSSB16"
Private Const FORM_TITLE = "ข้อมูลรายการสิ่งของ"
Private Const SCREEN_ID = "EMSSB16"

Private mCArray As CgrdArray
Private mCArraySelect As CgrdArray
Private mCGridEx As CGridEX
Private mLock As clsLockUI

Private blnConfirm As Boolean

Private Enum GRID_DATA
   COL_ORDER_DETAIL = 0
   COL_REF_QUANTITY
   COL_UNIT_NAME
   COL_REF_PRICE
   COL_REMAIN_QTY
   COL_SELECT
   COL_COUNT
End Enum

Public Property Get GET_CARRAY_SELECT() As CgrdArray
   Set GET_CARRAY_SELECT = mCArraySelect
End Property

Public Property Let SET_CARRAY_SELECT(ByVal val As CgrdArray)
   Set mCArraySelect = val
End Property

Public Property Get GET_CONFIRM() As Boolean
   GET_CONFIRM = blnConfirm
End Property

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Me.Caption = FORM_TITLE & " [" & Format_ScreenNo(SCREEN_ID, gCurrAppPartType) & "]"
   
   Call InitForm_Style(Me, True, True, True)
   Call initGrid
   Call CenterForm(Me)
   Call LoadControl
   Call SetUI
   Call HaveData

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
   
   Set mCArray = New CgrdArray
   Set mCGridEx = New CGridEX
   
   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายการสิ่งของ", 41, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนสั่งซื้อ", 13, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 11, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาหน่วยละ", 15, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "คงเหลือ", 10, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditNone, "ตรวจรับ", 10, jgexAlignCenter)

   m_TotalWidth = 100
   
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 320)
   Call mCArray.init(GRID_DATA.COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub LoadControl()
On Error GoTo ErrHandle

   Dim tabIndex As Integer

   Call SetTabIndex(grdData, tabIndex)
   
   Call SetTabIndex(cmdSelect, tabIndex)
   Call SetTabIndex(cmdExit, tabIndex)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadControl")
   Err.Raise gErrhandler.LastErrNo, "LoadControl", gErrhandler.LastErrMsg
End Sub

Private Sub HaveData()
On Error GoTo ErrHandle
   
   Dim i As Integer
   Dim blnHaveSelect As Boolean
   
   For i = 1 To mCArray.ItemCount
      If mCArray.data(i, GRID_DATA.COL_SELECT) = Checked Then
         blnHaveSelect = True
         Exit For
      End If
   Next
   
   cmdSelect.Enabled = blnHaveSelect

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "HaveData")
   Err.Raise gErrhandler.LastErrNo, "HaveData", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex(frmUI As control, ByRef Index As Integer, Optional ByVal TabStop As Boolean = True)
On Error GoTo ErrHandle

   If Not TypeOf frmUI Is Frame And _
      Not TypeOf frmUI Is GridEX And _
      Not TypeOf frmUI Is SmartTab And _
      Not TypeOf frmUI Is CheckBox And _
      Not TypeOf frmUI Is MaskEdBox And _
      Not TypeOf frmUI Is ComboSelect And _
      Not TypeOf frmUI Is SmartTextBox And _
      Not TypeOf frmUI Is CommandButton And _
      Not TypeOf frmUI Is OptionButton Then GoTo BEFORE_EXIT

   If Index < 0 Then GoTo BEFORE_EXIT

   frmUI.tabIndex = Index
   frmUI.TabStop = TabStop

   Index = Index + 1

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub SetUI()
On Error GoTo ErrHandle

   Dim i As Integer
   Dim pdata(GRID_DATA.COL_COUNT) As String
   Dim tmpData() As String
   
   mCArray.Clear
   
   For i = 1 To mCArraySelect.ItemCount
      pdata(GRID_DATA.COL_ORDER_DETAIL) = mCArraySelect.data(i, LST_REF_DETAIL.COL_ORDER_DETAIL)
      pdata(COL_REF_QUANTITY) = Format_Number(mCArraySelect.data(i, LST_REF_DETAIL.COL_REF_QUANTITY), 0, , True)
      pdata(COL_UNIT_NAME) = mCArraySelect.data(i, LST_REF_DETAIL.COL_UNIT_NAME)
      pdata(COL_REF_PRICE) = Format_Number(mCArraySelect.data(i, LST_REF_DETAIL.COL_REF_PRICE), , , True)
      pdata(COL_REMAIN_QTY) = Format_Number(mCArraySelect.data(i, LST_REF_DETAIL.COL_REMAIN_QTY), 0, , True)
      pdata(COL_SELECT) = Unchecked
      
      If Not mCArray.Add(pdata) Then
         GoTo BEFORE_EXIT
      End If
   Next
   
   mCGridEx.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetUI")
   Err.Raise gErrhandler.LastErrNo, "SetUI", gErrhandler.LastErrMsg
End Sub

Private Sub SelectData()
On Error GoTo ErrHandle
   
   Dim i As Integer
   
   For i = mCArray.ItemCount To 1 Step -1
      If mCArray.data(i, GRID_DATA.COL_SELECT) = Unchecked Then
         Call mCArraySelect.Remove(i)
      End If
   Next
   
   blnConfirm = True
   
   Call Unload(Me)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectData")
   Err.Raise gErrhandler.LastErrNo, "SelectData", gErrhandler.LastErrMsg
End Sub

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SelectData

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

Private Sub grdData_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If grdData.COL - 1 <> GRID_DATA.COL_SELECT Then GoTo BEFORE_EXIT
   
   mCArray.data(grdData.row, GRID_DATA.COL_SELECT) = IIf(CBool(mCArray.data(grdData.row, GRID_DATA.COL_SELECT)), Unchecked, Checked)
   
   Call mCGridEx.RefreshRowIndex(grdData.row)
   Call HaveData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
   Call Unload(Me)
End Sub

Private Sub Form_Unload(Cancel As Integer)
   Set mLock = Nothing
   Set mCArray = Nothing
   Set mCGridEx = Nothing
End Sub

Public Sub Clear()
   Set mCArraySelect = Nothing
End Sub
