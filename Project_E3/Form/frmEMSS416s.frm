VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GRIDEX20.OCX"
Begin VB.Form frmEMSS416s 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหารหัสความก้าวหน้าการซ่อม"
   ClientHeight    =   4935
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5775
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4935
   ScaleWidth      =   5775
   StartUpPosition =   1  'CenterOwner
   Begin VB.ComboBox cboProg_repair 
      Height          =   315
      ItemData        =   "frmEMSS416s.frx":0000
      Left            =   600
      List            =   "frmEMSS416s.frx":000A
      Style           =   2  'Dropdown List
      TabIndex        =   4
      Top             =   120
      Width           =   2235
   End
   Begin VB.CommandButton cmdCancel 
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
      Column(1)       =   "frmEMSS416s.frx":0026
      Column(2)       =   "frmEMSS416s.frx":0142
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS416s.frx":025E
      FormatStyle(2)  =   "frmEMSS416s.frx":03BA
      FormatStyle(3)  =   "frmEMSS416s.frx":046A
      FormatStyle(4)  =   "frmEMSS416s.frx":051E
      FormatStyle(5)  =   "frmEMSS416s.frx":05F6
      FormatStyle(6)  =   "frmEMSS416s.frx":06AE
      ImageCount      =   0
      PrinterProperties=   "frmEMSS416s.frx":078E
   End
   Begin EMS.SmartTextBox txtProg_repair_name 
      Height          =   315
      Left            =   2910
      TabIndex        =   3
      Top             =   120
      Width           =   2775
      _ExtentX        =   4895
      _ExtentY        =   556
      BorderStyle     =   0
      BorderColor     =   0
      DisableBackColor=   14936298
      DisableForeColor=   16777215
      MaxValue        =   0
      MaxLength       =   0
      ScrollBars      =   0
      TabOnEnter      =   0   'False
      Text            =   ""
      ForeColor       =   -2147483630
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
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "เรียง"
      Height          =   195
      Left            =   180
      TabIndex        =   5
      Top             =   180
      Width           =   375
   End
End
Attribute VB_Name = "frmEMSS416s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Private Const CONST_COL_COUNT = 8
Private Const CONST_PROG_REPAIR_CODE = 0
Private Const CONST_PROG_REPAIR_NAME = 1
Private Const CONST_REMARK = 2
Private Const CONST_STATUS = 3
Private Const CONST_CREATE_USER = 4
Private Const CONST_CREATE_DATE = 5
Private Const CONST_UPDATE_USER = 6
Private Const CONST_UPDATE_DATE = 7

Private Const TITLE_NAME As String = "ค้นหารหัสความก้าวหน้าการซ่อม"
Private Const MODULE_NAME As String = "frmEMSS416s"
Private mLock As clsLockUI

Private mSelect As Boolean
Private mCode As String
Private mName As String

Public Property Get bSelect() As String
On Error GoTo ErrHandle

   bSelect = mSelect
   
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_bSelect")
   err.Raise gErrhandler.LastErrNo, "PropGet_Prog_bSelect", gErrhandler.LastErrMsg
End Property

Public Property Get Prog_Repair_Code() As String
On Error GoTo ErrHandle

   Prog_Repair_Code = mCode
   
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_Prog_Repair_Code")
   err.Raise gErrhandler.LastErrNo, "PropGet_Prog_Repair_Code", gErrhandler.LastErrMsg
End Property

Public Property Get Prog_Repair_Name() As String
On Error GoTo ErrHandle

   Prog_Repair_Name = mName
   
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_Prog_Repair_Name")
   err.Raise gErrhandler.LastErrNo, "PropGet_Prog_Repair_Name", gErrhandler.LastErrMsg
End Property

Private Sub cboProg_repair_click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not ListProgRepair Then
      GoTo BEFORE_EXIT
   End If
   Me.Enabled = True
   grdData.SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboProg_repair_click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   mSelect = False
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

   Me.Enabled = True
   grdData.SetFocus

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

   mSelect = False
'   mMP = Screen.MousePointer
   Screen.MousePointer = vbDefault

   Me.Caption = TITLE_NAME & " [" & SCREENNO(MODULE_NAME) & "]"
   Call InitForm_Style(Me)
   Call CenterForm(Me)
   Call InitGrid

   cboProg_repair.Clear
   cboProg_repair.AddItem "รหัสความก้าวหน้าการซ่อม"
   cboProg_repair.AddItem "ชื่อความก้าวหน้าการซ่อม"
   cboProg_repair.ListIndex = 0

   If Not ListProgRepair Then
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

Private Function ListProgRepair() As Boolean
On Error GoTo ErrHandle

   Dim i As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   Dim mRecordCount As Long
   Dim pData() As String
   Dim sOption As String

   ListProgRepair = False
   
   strServiceName = "E4_LstProgRepair"
   sOption = cboProg_repair.ListIndex + 1
   
   mCArray.Clear
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", sOption) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_List(gSASc, lngSout, lngRetCode, strRetMsg) Then
      GoTo BEFORE_EXIT
   End If
   
   mRecordCount = val(gSASc.SASDGetValue(lngSout, "ROW_COUNT"))
   ReDim pData(CONST_COL_COUNT - 1) As String
   
   For i = 1 To mRecordCount
   
      lngRow = i - 1

      pData(CONST_PROG_REPAIR_CODE) = SASDGetValue_Array(gSASc, lngSout, "PROG_REPAIR_CODE", lngRow)
      pData(CONST_PROG_REPAIR_NAME) = SASDGetValue_Array(gSASc, lngSout, "PROG_REPAIR_NAME", lngRow)
      pData(CONST_REMARK) = SASDGetValue_Array(gSASc, lngSout, "REMARK", lngRow)
      pData(CONST_CREATE_USER) = SASDGetValue_Array(gSASc, lngSout, "CREATE_USER", lngRow)
      pData(CONST_CREATE_DATE) = UserDateToThai(SASDGetValue_Array(gSASc, lngSout, "CREATE_DATETIME", lngRow))
      pData(CONST_UPDATE_USER) = SASDGetValue_Array(gSASc, lngSout, "UPDATE_USER", lngRow)
      pData(CONST_UPDATE_DATE) = UserDateToThai(SASDGetValue_Array(gSASc, lngSout, "UPDATE_DATETIME", lngRow))
      
      pData(CONST_STATUS) = SASDGetValue_Array(gSASc, lngSout, "STATUS", lngRow)
      
      If pData(CONST_STATUS) = "Y" Then
         pData(CONST_STATUS) = gOK
      ElseIf pData(CONST_STATUS) = "N" Then
         pData(CONST_STATUS) = gCANCEL
      End If
      
      If Not mCArray.Add(pData) Then
         GoTo BEFORE_EXIT
      End If
      
   Next i
   
   mCGridEx.Rebind
   
   ListProgRepair = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ListProgRepair")
   err.Raise gErrhandler.LastErrNo, "ListProgRepair", gErrhandler.LastErrMsg
End Function

Private Sub InitGrid()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสความก้าวหน้าการซ่อม", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อความก้าวหน้าการซ่อม", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุ", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ใช้/ยกเลิก", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้สร้าง", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่สร้าง", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้แก้ไข", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่แก้ไข", 0, jgexAlignCenter, , , False)
   
   m_TotalWidth = 4

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   grdData.ColumnAutoResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set frmEMSS416s = Nothing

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

Private Sub txtProg_repair_name_change()
On Error GoTo ErrHandle

   Call SetFocus_Grid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtProg_repair_name_change")
   err.Raise gErrhandler.LastErrNo, "txtProg_repair_name_change", gErrhandler.LastErrMsg
End Sub

Private Sub txtProg_repair_name_GotFocus()
On Error GoTo ErrHandle

   txtProg_repair_name.SelStart = 0
   txtProg_repair_name.SelLenth = Len(txtProg_repair_name.Text)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtProg_repair_name_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function SetFocus_Grid()
On Error GoTo ErrHandle

   Dim strFind As String
   Dim lngResult As Long

   strFind = txtProg_repair_name.Text
   lngResult = mCArray.FindPattern(cboProg_repair.ListIndex, strFind)
   If lngResult > 0 Then
      grdData.Row = lngResult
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
   mSelect = True
   mCode = mCArray.data(grdData.RowIndex(grdData.Row), CONST_PROG_REPAIR_CODE)
   mName = mCArray.data(grdData.RowIndex(grdData.Row), CONST_PROG_REPAIR_NAME)
   Me.Hide

   SelectID = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectID")
   err.Raise gErrhandler.LastErrNo, "SelectID", gErrhandler.LastErrMsg
End Function

Private Sub txtProg_repair_name_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle

   If KeyAscii = 13 Then
      Me.Enabled = True
      grdData.SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtProg_repair_name_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
