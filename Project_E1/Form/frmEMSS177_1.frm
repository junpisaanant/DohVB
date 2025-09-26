VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS177_1 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "เลือกเครื่องจักรกลทดแทน"
   ClientHeight    =   3945
   ClientLeft      =   3450
   ClientTop       =   3435
   ClientWidth     =   6120
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3945
   ScaleWidth      =   6120
   Begin VB.CommandButton cmdOk 
      Caption         =   "ตกลง"
      Height          =   375
      Left            =   4815
      TabIndex        =   3
      Top             =   3510
      Width           =   1230
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00E8EFE0&
      Caption         =   "เลือกเครื่องจักรกลทดแทน"
      Height          =   735
      Left            =   75
      TabIndex        =   4
      Top             =   2715
      Width           =   5970
      Begin VB.CommandButton cmdAddDetail 
         Caption         =   "เพิ่มเครื่องจักรกล"
         Height          =   360
         Left            =   2610
         TabIndex        =   1
         Top             =   180
         Width           =   1545
      End
      Begin VB.CommandButton CmdDeleteDetail 
         Caption         =   "ลบเครื่องจักรกล"
         Height          =   360
         Left            =   4260
         TabIndex        =   2
         Top             =   180
         Width           =   1545
      End
   End
   Begin GridEX20.GridEX GrdEX 
      Height          =   2580
      Left            =   60
      TabIndex        =   0
      Top             =   60
      Width           =   5985
      _ExtentX        =   10557
      _ExtentY        =   4551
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
      FormatStyle(1)  =   "frmEMSS177_1.frx":0000
      FormatStyle(2)  =   "frmEMSS177_1.frx":015C
      FormatStyle(3)  =   "frmEMSS177_1.frx":020C
      FormatStyle(4)  =   "frmEMSS177_1.frx":02C0
      FormatStyle(5)  =   "frmEMSS177_1.frx":0398
      FormatStyle(6)  =   "frmEMSS177_1.frx":0450
      FormatStyle(7)  =   "frmEMSS177_1.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmEMSS177_1.frx":0550
   End
End
Attribute VB_Name = "frmEMSS177_1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS177_1"
Private Const SCREEN_ID = "EMSS177_1"
Private Const TITLE_NAME = "ระบุเครื่องจักรกลทดแทน"

Private Type TypeMode
   Mode As Enum_ScrMode
End Type

Private mConfirmOK As Boolean
Private mCase As TypeMode
Private mKeyDetail As String

'########################## Detail เฉพาะ type  เครื่องจักรกลทดแทน ###########
Private Const CONST_COL_COUNT_D = 5
Private Const CONST_DOH_NO_D = 0  '[n]   หมายเลขเครื่องจักร
Private Const CONST_DOH_DESC_D = 1 '[n] รายละเอียดเครื่องจักร
Private Const CONST_DOH_ID_D = 2 '[n]   ID เครื่องจักร
Private Const CONST_DETAIL_ID_D = 3 '[n]   ID แผนจัดหา
Private Const CONST_FLAG_APPROVE_D = 4 '[n]   Flag อนุมัติ

'############################################################################
Private Const CONST_COL_COUNT_POPUP = 10
Private Const CONST_SELECT_POPUP = 0   ' เลือก
Private Const CONST_DOH_NO_POPUP = 1   ' หมายเลขเครื่องจักร
Private Const CONST_EQ_CAP_NAME_POPUP = 2 'สมรรถนะ
Private Const CONST_EQ_MAKE_NAME_POPUP = 3 'ยี่ห้อ
Private Const CONST_LICENSE_NUM_POPUP = 4 'หมายเลขทะเบียน
Private Const CONST_ENGINE_NUM_POPUP = 5 'หมายเลขเครื่องยนต์
Private Const CONST_CHASSIS_NUM_POPUP = 6  'หมายเลขคัชซีส์(ตัวรถ)
Private Const CONST_ENGINE_CUR_NUM_POPUP = 7 'หมายเลขเครื่องยนต์ปัจจุบัน
Private Const CONST_DOH_ID_POPUP = 8 'ID ของเครื่องจักรกล
Private Const CONST_EQ_NUM_POPUP = 9 'Running


Private Const COLL_DOH_ID = 0
Private Const COLL_DOH_NO = 1
Private Const COLL_RENT_GROUP_NAME = 2
Private Const COLL_GRID_ROW = 3
Private Const COLL_COUNT = 4

Private mCArray As CgrdArray
Private mCGridEX As CGridEX

Private mEQ_TYPE_CODE As String
Private mRENT_GROUP_CODE As String
Private mEQ_TYPE_NAME As String
Private mRENT_GROUP_NAME As String
Private mDohColl As Collection
Private mGridRow As Long

Public Property Let GRID_ROW(val As Long)
   mGridRow = val
End Property

Public Property Get DOH_COLL() As Collection
   Set DOH_COLL = mDohColl
End Property
Public Property Set DOH_COLL(val As Collection)
   Set mDohColl = val
End Property

Public Property Let gEQ_TYPE_CODE(pData As String)
   mEQ_TYPE_CODE = pData
End Property

Public Property Let gRENT_GROUP_CODE(pData As String)
   mRENT_GROUP_CODE = pData
End Property

Public Property Let gEQ_TYPE_NAME(pData As String)
   mEQ_TYPE_NAME = pData
End Property

Public Property Let gRENT_GROUP_NAME(pData As String)
   mRENT_GROUP_NAME = pData
End Property


Public Property Let gKeyDetail(pData As String)
   mKeyDetail = pData
End Property

Public Property Let gCase(pData As Enum_ScrMode)
   mCase.Mode = pData
End Property

Public Property Get gConfirmOK() As Boolean
   gConfirmOK = mConfirmOK
End Property

Private Sub CmdAddDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ShowPopUpMachine

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAddDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ShowPopUpMachine()
On Error GoTo ErrHandle
Dim frm As frmEMSS128_3
Dim TmpCol As Collection
Dim i As Long
Dim tmpArray As CgrdArray

   Set frm = New frmEMSS128_3
   
   frm.gFlagCheckboxInGrid = True
   
   Load frm
   frm.Show vbModal
   If frm.SelectCancel Then GoTo BEFORE_EXIT
   Set tmpArray = frm.gARRAY_DOH_ID
   Set TmpCol = New Collection
   For i = 1 To tmpArray.ItemCount
      ReDim pData2(COLL_COUNT - 1) As String
      If Not ChkDupp(tmpArray(i, COLL_DOH_NO)) Then GoTo NEXT_LOOP
      pData2(COLL_DOH_NO) = tmpArray(i, COLL_DOH_NO)
      pData2(COLL_RENT_GROUP_NAME) = tmpArray(i, COLL_RENT_GROUP_NAME)
      pData2(COLL_DOH_ID) = tmpArray(i, COLL_DOH_ID)
      If mGridRow <> 0 Then pData2(COLL_GRID_ROW) = mGridRow
      mCArray.Add pData2
      mDohColl.Add pData2
NEXT_LOOP:
   Next i
   mCGridEX.Rebind
   
   
BEFORE_EXIT:
   Unload frm
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpMachine")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpMachine", gErrhandler.LastErrMsg
End Sub
Private Function ChkDupp(DohNo As String) As Boolean
On Error GoTo ErrHandle
   Dim i As Long
   ChkDupp = False
   For i = 1 To mCArray.ItemCount
      If mCArray(i, COLL_DOH_NO) = DohNo Then GoTo BEFORE_EXIT
   Next i
   ChkDupp = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChkDupp")
   Err.Raise gErrhandler.LastErrNo, "ChkDupp", gErrhandler.LastErrMsg
End Function

Private Sub CmdDeleteDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim iRow As Long
Dim data() As String
If GrdEX.row <= 0 Then GoTo BEFORE_EXIT
If mCArray.ItemCount <= 0 Then GoTo BEFORE_EXIT
      iRow = GrdEX.row
      If MsgBox(GetMsg(Delete_Data_Confirm, "เครื่องจักรกล"), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
      mDohColl.Remove (GrdEX.row)
      mCArray.Remove GrdEX.RowIndex(GrdEX.row)
      mCGridEX.Rebind
      
      Call Cmd_Enable
      If GrdEX.ItemCount <> 0 Then
        GrdEX.row = iRow
      End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "CmdDeleteDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub cmdOk_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   mConfirmOK = True
   Unload Me
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOk_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

      Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function FIllDataFromCollection()
On Error GoTo ErrHandle
   Dim i As Long
   Dim data() As String
   Dim tmpString() As String
   If mDohColl Is Nothing Then GoTo BEFORE_EXIT
   
   If mDohColl.count <= 0 Then GoTo BEFORE_EXIT
   
   For i = 1 To mDohColl.count
      ReDim tmpString(COLL_COUNT) As String
      data = mDohColl(i)
      tmpString(COLL_DOH_ID) = data(COLL_DOH_ID)
      tmpString(COLL_DOH_NO) = data(COLL_DOH_NO)
      tmpString(COLL_RENT_GROUP_NAME) = data(COLL_RENT_GROUP_NAME)
      mCArray.Add tmpString
   Next i
   
   mCGridEX.Rebind
   CmdDeleteDetail.enabled = True
   cmdOk.enabled = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FIllDataFromCollection")
   Err.Raise gErrhandler.LastErrNo, "FIllDataFromCollection", gErrhandler.LastErrMsg
End Function
Private Sub Form_Load()
On Error GoTo ErrHandle
Set mLock = New clsLockUI
Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

   mConfirmOK = False
   Call InitForm_Style(Me, True, True, True)
   Call CenterForm(Me)
   Call InitialGrid
   Call Cmd_Enable
   Call FIllDataFromCollection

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

If Not mCArray Is Nothing Then Set mCArray = Nothing
If Not mCGridEX Is Nothing Then Set mCGridEX = Nothing
If Not mLock Is Nothing Then Set mLock = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub InitialGrid()
On Error GoTo ErrHandle

Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Call Grid_Init_Default(GrdEX, False, True, True)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "DOH_ID_D", 0, jgexAlignCenter, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายละเอียดเครื่องจักรกล", 4, jgexAlignLeft)

m_TotalWidth = 6
      
Call CrateGrid(GrdEX, m_GXColumns, m_TotalWidth)

Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray
Call mCArray.init(COLL_COUNT)
Call mCGridEX.InitObject(GrdEX, mCArray, , False)
mCGridEX.AutoSortColumn = False
mCGridEX.NotColumnResize = False
mCGridEX.Rebind
GrdEX.ColumnAutoResize = True


   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialGrid")
   Err.Raise gErrhandler.LastErrNo, "InitialGrid", gErrhandler.LastErrMsg
End Sub

Private Sub Cmd_Enable()
On Error GoTo ErrHandle

If mCase.Mode <> Initial Then
   If mCArray.ItemCount > 0 Then
      cmdAddDetail.enabled = True
      CmdDeleteDetail.enabled = True
      cmdOk.enabled = True
   Else
      cmdAddDetail.enabled = True
'      cmdDeleteDetail.enabled = False
'      cmdOk.enabled = False
   End If
Else ' ดูอย่างเดียว
  ' Call SET_ENABLE_UI(False, cmdExit.Name)
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Cmd_Enable")
   Err.Raise gErrhandler.LastErrNo, "Cmd_Enable", gErrhandler.LastErrMsg
End Sub

Private Sub SET_ENABLE_UI(ByVal pBlnEnabled As Boolean, Optional ByVal pNameNotEnabled As String)
On Error GoTo ErrHandle
Dim UI As control

For Each UI In Controls
   If TypeOf UI Is SmartTextBox Then
      UI.enabled = pBlnEnabled
   ElseIf TypeOf UI Is CommandButton Then
      If Trim$(pNameNotEnabled) = UI.Name Then
         UI.enabled = Not pBlnEnabled
      Else
         UI.enabled = pBlnEnabled
      End If
   ElseIf TypeOf UI Is CheckBox Then
      UI.enabled = pBlnEnabled
   ElseIf TypeOf UI Is OptionButton Then
      UI.enabled = pBlnEnabled
   ElseIf TypeOf UI Is MaskEdBox Then
      UI.enabled = pBlnEnabled
   End If
Next

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SET_ENABLE_UI")
   Err.Raise gErrhandler.LastErrNo, "SET_ENABLE_UI", gErrhandler.LastErrMsg
End Sub

Private Sub Add_Data_To_Grid()
On Error GoTo ErrHandle
Dim pData(CONST_COL_COUNT_D - 1) As String

'pData(CONST_DOH_NO) = MskMachine.Text
'pData(CONST_EQUIP_NAME) = Trim$(txtMachineDesc.Text)
'pData(CONST_UNIT_PRICE) = Trim$(txtPrice.Text)
'pData(CONST_MARK) = Trim$(txtMark.Text)
'pData(CONST_DOH_ID) = Trim$(MskMachine.Tag)
'
'pData(CONST_NO) = grdEX.ItemCount + 1
'pData(CONST_DOC_NO2) = ""
'pData(CONST_JN1_D_ID) = ""
'pData(CONST_EQUIP_AUDIT_NAME) = ""
'pData(CONST_FLAG_EQUIP_AUDIT) = "N"
mCArray.Add pData
mCGridEX.Rebind
GrdEX.row = GrdEX.ItemCount

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Add_Data_To_Grid")
   Err.Raise gErrhandler.LastErrNo, "Add_Data_To_Grid", gErrhandler.LastErrMsg
End Sub

