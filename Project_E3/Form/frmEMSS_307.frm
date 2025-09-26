VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS_307 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาเกรดน้ำมัน"
   ClientHeight    =   6120
   ClientLeft      =   4440
   ClientTop       =   2340
   ClientWidth     =   8820
   ForeColor       =   &H00000000&
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6120
   ScaleWidth      =   8820
   ShowInTaskbar   =   0   'False
   Begin EMS.SmartTextBox txtData 
      Height          =   315
      Left            =   2280
      TabIndex        =   5
      Top             =   120
      Width           =   6435
      _ExtentX        =   11351
      _ExtentY        =   556
      BorderStyle     =   0
      BorderColor     =   0
      DisableForeColor=   0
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
   Begin VB.ComboBox cboOrder 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00000000&
      Height          =   315
      ItemData        =   "frmEMSS_307.frx":0000
      Left            =   600
      List            =   "frmEMSS_307.frx":0002
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   120
      Width           =   1635
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   300
      Left            =   7620
      TabIndex        =   3
      Top             =   5730
      Width           =   1100
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   300
      Left            =   120
      TabIndex        =   2
      Top             =   5730
      Width           =   1100
   End
   Begin GridEX20.GridEX grdData 
      Height          =   5175
      Left            =   120
      TabIndex        =   1
      Top             =   480
      Width           =   8565
      _ExtentX        =   15108
      _ExtentY        =   9128
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      MethodHoldFields=   -1  'True
      AllowColumnDrag =   0   'False
      ForeColorInfoText=   8421504
      BackColorInfoText=   14737632
      ForeColorHeader =   0
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      BackColorGBBox  =   8421504
      BackColorHeader =   14737632
      DataMode        =   99
      GridLinesColor  =   8421504
      BackColorBkg    =   16777215
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   3
      Column(1)       =   "frmEMSS_307.frx":0004
      Column(2)       =   "frmEMSS_307.frx":0134
      Column(3)       =   "frmEMSS_307.frx":0240
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS_307.frx":0340
      FormatStyle(2)  =   "frmEMSS_307.frx":0478
      FormatStyle(3)  =   "frmEMSS_307.frx":0528
      FormatStyle(4)  =   "frmEMSS_307.frx":05DC
      FormatStyle(5)  =   "frmEMSS_307.frx":0690
      FormatStyle(6)  =   "frmEMSS_307.frx":0748
      ImageCount      =   0
      PrinterProperties=   "frmEMSS_307.frx":0828
   End
   Begin VB.Label Label8 
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "เรียง"
      Height          =   375
      Left            =   180
      TabIndex        =   4
      Top             =   120
      Width           =   435
   End
End
Attribute VB_Name = "frmEMSS_307"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const CONST_COL_COUNT = 8

Private Const CONST_PETROL_GRADE_ORDER = 0
Private Const CONST_PETROL_GRADE_GROUP = 1
Private Const CONST_PETROL_GRADE_CODE = 2
Private Const CONST_PETROL_GRADE_DESC = 3
Private Const CONST_UNIT_SHORT_NAME = 4

Private Const CONST_PETROL_GRADE_ID = 5
Private Const CONST_UNIT_ID = 6
Private Const CONST_STATUS = 7

Private mCGridEX As CGridEX
Private mCArray As CGrdArray

Private mMP As Long
Private mPetrolGradeCode As String
Private mPetrolGradeDesc As String
Private mPetrolGradeID As String
Private mUnitShortName As String
Private mSelect As Boolean
Private mServiceOptionEx As Boolean
Private mPetrolControlID As String
Private mYearMonth As String
Private mStatus As String
Private mGroup As String

Private Const TITLE_NAME As String = "ข้อมูลชนิดน้ำมัน"
Private Const MODULE_NAME As String = "frmEMSS_307"
Private mLock As clsLockUI

Private Sub cboOrder_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not ListPetrolGrade Then
      GoTo BEFORE_EXIT
   End If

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

Private Sub cmdClose_Click()
On Error GoTo ErrHandle

   Me.Hide
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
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

   Call SelectPetrolGrade
   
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

Private Sub Form_Load()
0 On Error GoTo ErrHandle

   mMP = Screen.MousePointer
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   Call InitForm_Style(Me)
   Call initGrid
   cmdSelect.Enabled = False
   mSelect = False

   Call CenterForm(Me)
   Me.Caption = TITLE_NAME & " [" & SCREENNO(MODULE_NAME) & "]"
   cboOrder.AddItem "ลำดับชนิดน้ำมัน"
   cboOrder.AddItem "รหัสชนิดน้ำมัน"
   If cboOrder.ListCount > 0 Then
      cboOrder.listindex = 0
   End If
   
   If mServiceOptionEx Then
      cboOrder.Enabled = False
      txtData.Enabled = False
   Else
      cboOrder.Enabled = True
      txtData.Enabled = True
   End If

'   Screen.MousePointer = vbDefault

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

   Set mLock = Nothing
'   Screen.MousePointer = vbDefault
   Set frmEMSS_307 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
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

   Set mCGridEX = New CGridEX
   Set mCArray = New CGrdArray

   Call Grid_Init_Default(grdData, False, True, True)
   
   If Not mServiceOptionEx Then
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับชนิดน้ำมัน", 3, jgexAlignCenter)
   Else
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับชนิดน้ำมัน", 0, jgexAlignCenter, , , False)
   End If
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "กลุ่มน้ำมัน", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสชนิดน้ำมัน", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อชนิดน้ำมัน", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 2, jgexAlignCenter)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, jgexNoButton, , False)
   
   
   m_TotalWidth = 16

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)
   
   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = False
   grdData.ColumnAutoResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function ListPetrolGrade() As Boolean
On Error GoTo ErrHandle

   Dim i As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   
   Dim strServiceName As String
   Dim strServiceOption As String
   
   Dim lngRetCode As Long
   Dim lngRecordCount As Long
   Dim strRetMsg As String
   Dim pData() As String
   
   Dim cls As clsPipeData

   ListPetrolGrade = False
   
   If Not mServiceOptionEx Then
      strServiceName = "E3_LstPetrolGrade"
      strServiceOption = cboOrder.listindex + 1
   Else
      strServiceName = "E3_LstPetrolGrade3"
   End If
   
   mCArray.Clear
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not mServiceOptionEx Then
      If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", strServiceOption) Then
         GoTo BEFORE_EXIT
      End If
      If Not SASDAddVar(gSASc, lngSin, "STATUS", mStatus) Then
         GoTo BEFORE_EXIT
      End If
   Else
      If Not SASDAddVar(gSASc, lngSin, "PETROL_CONTROL_ID", mPetrolControlID) Then
         GoTo BEFORE_EXIT
      End If
'      If Not SASDAddVar(gSaSc, lngSin, "YEAR_MONTH", mYearMonth) Then
'         GoTo BEFORE_EXIT
'      End If
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_List(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   lngRecordCount = val(gSASc.SASDGetValue(lngSout, "ROW_COUNT"))
   ReDim pData(CONST_COL_COUNT - 1) As String
   
   Set cls = New clsPipeData
   
   With cls
      
      If Not .init(gSASc, ColumnPipe, lngRecordCount, CONST_COL_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If
      
      Call .SetValue(CONST_PETROL_GRADE_ORDER, "PETROL_GRADE_ORDER")
      Call .SetValue(CONST_PETROL_GRADE_GROUP, "GROUP_SHORT_NAME")
      Call .SetValue(CONST_PETROL_GRADE_CODE, "PETROL_GRADE_CODE")
      Call .SetValue(CONST_PETROL_GRADE_DESC, "PETROL_GRADE_DESC")
      Call .SetValue(CONST_UNIT_SHORT_NAME, "UNIT_SHORT_NAME")
      Call .SetValue(CONST_PETROL_GRADE_ID, "PETROL_GRADE_ID")

      
      For i = 1 To lngRecordCount
         
         pData(CONST_STATUS) = .GetValue(CONST_STATUS)
         
         pData(CONST_PETROL_GRADE_ORDER) = .GetValue(CONST_PETROL_GRADE_ORDER)
         pData(CONST_PETROL_GRADE_GROUP) = .GetValue(CONST_PETROL_GRADE_GROUP)
         pData(CONST_PETROL_GRADE_CODE) = .GetValue(CONST_PETROL_GRADE_CODE)
         pData(CONST_PETROL_GRADE_DESC) = .GetValue(CONST_PETROL_GRADE_DESC)
         pData(CONST_UNIT_SHORT_NAME) = .GetValue(CONST_UNIT_SHORT_NAME)
         pData(CONST_PETROL_GRADE_ID) = .GetValue(CONST_PETROL_GRADE_ID)
         
         If Not mCArray.Add(pData) Then
            GoTo BEFORE_EXIT
         End If
      Next i
   
   End With
   
   mCGridEX.Rebind
   
   If mCArray.ItemCount > 0 Then
      cmdSelect.Enabled = True
   Else
      cmdSelect.Enabled = False
   End If
   
   ListPetrolGrade = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ListPetrolGrade")
   err.Raise gErrhandler.LastErrNo, "ListPetrolGrade", gErrhandler.LastErrMsg
End Function

Private Sub grdData_DblClick()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SelectPetrolGrade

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
      Call SelectPetrolGrade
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

Private Sub grdData_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

'   If KeyAscii = 13 Then
'      Call SelectPetrolGrade
'   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SelectPetrolGrade()
On Error GoTo ErrHandle
   
   If grdData.row <= 0 Then
      GoTo BEFORE_EXIT
   End If
   
   mSelect = True
   mPetrolGradeID = mCArray.data(grdData.RowIndex(grdData.row), CONST_PETROL_GRADE_ID)
   mPetrolGradeCode = mCArray.data(grdData.RowIndex(grdData.row), CONST_PETROL_GRADE_CODE)
   mPetrolGradeDesc = mCArray.data(grdData.RowIndex(grdData.row), CONST_PETROL_GRADE_DESC)
   mUnitShortName = mCArray.data(grdData.RowIndex(grdData.row), CONST_UNIT_SHORT_NAME)
   mGroup = mCArray.data(grdData.RowIndex(grdData.row), CONST_PETROL_GRADE_GROUP)
   
   Me.Hide
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectPetrolGrade")
   err.Raise gErrhandler.LastErrNo, "SelectPetrolGrade", gErrhandler.LastErrMsg
End Sub

Private Sub txtData_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtData)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtData_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtData_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle

   If KeyAscii = 13 Then
      SendKeys "{TAB}"
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtData_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtData_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle

   Dim strData As String
   Dim lngCol As Long

   If KeyCode <> 13 Then
   
      strData = txtData.Text
      
      If cboOrder.listindex = 0 Then
         lngCol = CONST_PETROL_GRADE_ORDER
      ElseIf cboOrder.listindex = 1 Then
         lngCol = CONST_PETROL_GRADE_CODE
      End If
      
      grdData.row = mCArray.FindPattern(lngCol, strData)
      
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

Public Property Get Selected() As Boolean
   Selected = mSelect
End Property

Public Property Get PetrolGradeCode() As String
   PetrolGradeCode = mPetrolGradeCode
End Property

Public Property Get PetrolGradeID() As String
   PetrolGradeID = mPetrolGradeID
End Property

Public Property Get PetrolGradeDesc() As String
   PetrolGradeDesc = mPetrolGradeDesc
End Property

Public Property Get UnitShortName() As String
   UnitShortName = mUnitShortName
End Property

Public Property Let ServiceOptionEx(flag As Boolean)
   mServiceOptionEx = flag
End Property

Public Property Let PetrolControlID(ID As String)
   mPetrolControlID = ID
End Property

Public Property Let YearMonth(ym As String)
   mYearMonth = ym
End Property

Public Property Let Status(pStatus As String)
   mStatus = pStatus
End Property

Public Property Get PetrolGradeGroup() As String
   PetrolGradeGroup = mGroup
End Property
