VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS827 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาจน.2"
   ClientHeight    =   5340
   ClientLeft      =   2835
   ClientTop       =   2835
   ClientWidth     =   8385
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5340
   ScaleWidth      =   8385
   Begin VB.CheckBox ChkSelect 
      Height          =   225
      Left            =   90
      TabIndex        =   10
      TabStop         =   0   'False
      Top             =   1350
      Width           =   225
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1155
      Left            =   60
      TabIndex        =   7
      Top             =   120
      Width           =   8235
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   6780
         TabIndex        =   2
         Top             =   240
         Width           =   1335
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   6780
         TabIndex        =   3
         Top             =   645
         Width           =   1335
      End
      Begin EMS.SmartTextBox txtTime 
         Height          =   315
         Left            =   4590
         TabIndex        =   1
         Top             =   435
         Width           =   960
         _ExtentX        =   1693
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
         InputStyle      =   1
         MaxValue        =   0
         MaxLength       =   2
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
      Begin EMS.SmartTextBox txtYear 
         Height          =   315
         Left            =   2280
         TabIndex        =   0
         Top             =   450
         Width           =   705
         _ExtentX        =   1244
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
         InputStyle      =   1
         MaxValue        =   9999
         MaxLength       =   4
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
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ปีงบประมาณที่ได้รับอนุมัติ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   420
         TabIndex        =   9
         Top             =   495
         Width           =   1785
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ครั้งที่ "
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4110
         TabIndex        =   8
         Top             =   480
         Width           =   420
      End
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   60
      TabIndex        =   5
      Top             =   4860
      Width           =   1230
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   7080
      TabIndex        =   6
      Top             =   4860
      Width           =   1230
   End
   Begin GridEX20.GridEX grdEX 
      Height          =   3195
      Left            =   60
      TabIndex        =   4
      Top             =   1605
      Width           =   8205
      _ExtentX        =   14473
      _ExtentY        =   5636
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
      RowHeaders      =   -1  'True
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   4
      Column(1)       =   "frmEMSS827.frx":0000
      Column(2)       =   "frmEMSS827.frx":0148
      Column(3)       =   "frmEMSS827.frx":0270
      Column(4)       =   "frmEMSS827.frx":0384
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS827.frx":04B4
      FormatStyle(2)  =   "frmEMSS827.frx":0610
      FormatStyle(3)  =   "frmEMSS827.frx":06C0
      FormatStyle(4)  =   "frmEMSS827.frx":0774
      FormatStyle(5)  =   "frmEMSS827.frx":084C
      FormatStyle(6)  =   "frmEMSS827.frx":0904
      ImageCount      =   0
      PrinterProperties=   "frmEMSS827.frx":09E4
   End
   Begin VB.Label lblSelect 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      Caption         =   "เลือกทั้งหมด "
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   400
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Index           =   1
      Left            =   390
      MouseIcon       =   "frmEMSS827.frx":0BBC
      MousePointer    =   99  'Custom
      TabIndex        =   11
      Top             =   1350
      Width           =   900
   End
End
Attribute VB_Name = "frmEMSS827"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS827"
Private Const TITLE_NAME = "ค้นหาครั้งที่"
Private Const SCREEN_ID = "EMSS827"

Private Const CONST_COL_COUNT = 12
Private Const CONST_CHKBOX = 0
Private Const CONST_BUDGET_YEAR = 1
Private Const CONST_TIMES_NO = 2
Private Const CONST_DOH_NO = 3
Private Const CONST_DOH_NAME = 4
Private Const CONST_VALUE_FINANCE_MINISTRY = 5
Private Const CONST_DOH_ID = 6
Private Const CONST_APPROVE_ID = 7
Private Const CONST_JN2_ID = 8
Private Const CONST_FLAG_HAVE_DIS = 9
Private Const CONST_LAST_EST_PRICE_MIN = 10
Private Const CONST_PRESENT_VALUE = 11
Private mCArray As CgrdArray
Private mCGridEx As CGridEX

'Input
Private mDISPOSAL_METHOD_ID As String
Private mDISPOSAL_ID As String

'Output
Private mSelectedIndex As Long
Private mDialogResult As VbMsgBoxResult

Public Property Get DialogResult() As VbMsgBoxResult
   DialogResult = mDialogResult
End Property

Public Property Let in_DISPOSAL_METHOD_ID(pData As String)
   mDISPOSAL_METHOD_ID = pData
End Property

Public Property Let in_DISPOSAL_ID(pData As String)
   mDISPOSAL_ID = pData
End Property

Public Property Get SelectedIndex() As Long
   SelectedIndex = mSelectedIndex
End Property

Public Property Get ItemCount() As Long
   ItemCount = mCArray.ItemCount
End Property

Public Property Get CheckedCount() As Long
   Dim i As Integer
   Dim n As Integer
   For i = 1 To mCArray.ItemCount
      If val(mCArray.data(i, CONST_CHKBOX)) <> 0 Then
         n = n + 1
      End If
   Next
   CheckedCount = n
End Property

Public Property Get IsChecked(ByVal Index As Long) As Boolean
   IsChecked = val(mCArray.data(Index + 1, CONST_CHKBOX)) <> 0
End Property

Public Property Get out_BUDGET_YEAR(ByVal Index As Long) As String
   out_BUDGET_YEAR = mCArray.data(Index + 1, CONST_BUDGET_YEAR)
End Property

Public Property Get out_TIMES_NO(ByVal Index As Long) As String
   out_TIMES_NO = mCArray.data(Index + 1, CONST_TIMES_NO)
End Property

Public Property Get out_DOH_NO(ByVal Index As Long) As String
   out_DOH_NO = mCArray.data(Index + 1, CONST_DOH_NO)
End Property

Public Property Get out_DOH_NAME(ByVal Index As Long) As String
   out_DOH_NAME = mCArray.data(Index + 1, CONST_DOH_NAME)
End Property

Public Property Get out_VALUE_FINANCE_MINISTRY(ByVal Index As Long) As String
   out_VALUE_FINANCE_MINISTRY = mCArray.data(Index + 1, CONST_VALUE_FINANCE_MINISTRY)
End Property

Public Property Get out_LAST_EST_PRICE_MIN(ByVal Index As Long) As String
   out_LAST_EST_PRICE_MIN = mCArray.data(Index + 1, CONST_LAST_EST_PRICE_MIN)
End Property

Public Property Get out_PRESENT_VALUE(ByVal Index As Long) As String
   out_PRESENT_VALUE = mCArray.data(Index + 1, CONST_PRESENT_VALUE)
End Property

Public Property Get out_DOH_ID(ByVal Index As Long) As String
   out_DOH_ID = mCArray.data(Index + 1, CONST_DOH_ID)
End Property

Public Property Get out_APPROVE_ID(ByVal Index As Long) As String
   out_APPROVE_ID = mCArray.data(Index + 1, CONST_APPROVE_ID)
End Property

Public Property Get out_JN2_ID(ByVal Index As Long) As String
   out_JN2_ID = mCArray.data(Index + 1, CONST_JN2_ID)
End Property

Public Property Get out_FLAG_HAVE_DIS(ByVal Index As Long) As String
   out_FLAG_HAVE_DIS = mCArray.data(Index + 1, CONST_FLAG_HAVE_DIS)
End Property

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call ClearTextBox
ChkSelect.value = vbUnchecked
mCArray.Clear
mCGridEx.DataClear
mCGridEx.Rebind
cmdOK.enabled = False
mLock.UnlockUI
txtYear.SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
mDialogResult = vbCancel
Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdExit_Click", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

ValidateData = False

'If Trim$(txtYear.Text) = "" And Trim$(txtTime.Text) = "" Then
'   Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
'   mLock.UnlockUI
'   txtYear.SetFocus
'   GoTo BEFORE_EXIT
'End If

If Not Validate_Year(txtYear, False) Then
   mLock.UnlockUI
   txtYear.SetFocus
   GoTo BEFORE_EXIT
End If

If Trim(txtTime.Text) <> "" Then
   If Not IsNumeric(txtTime.Text) Then
        Call GetResMsg(0, GetMsg(Invalid_Data, "ครั้งที่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
        mLock.UnlockUI
        txtTime.SetFocus
        GoTo BEFORE_EXIT
   End If
End If

ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function LoadData(ByRef ErrCode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim sYear As String, sTime As String
Dim mServiceName As String

mCArray.Clear
mCGridEx.DataClear
sYear = Trim$(txtYear.Text)
sTime = Trim$(txtTime.Text)

pSASD = gSaSc.SASDAlloc
If Not modUtil.SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "DISPOSAL_METHOD_ID", mDISPOSAL_METHOD_ID) Then GoTo BEFORE_EXIT
If sYear <> "" Then
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sYear) Then GoTo BEFORE_EXIT
End If
If sTime <> "" Then
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "TIMES_NO", sTime) Then GoTo BEFORE_EXIT
End If
If mDISPOSAL_ID <> "" Then
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "DISPOSAL_ID", mDISPOSAL_ID) Then GoTo BEFORE_EXIT
End If
mServiceName = "E8_SrhDefineTimes"
If Not CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT

If rcode <= 0 Then
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, RET_CODE)
If val(sData) = RET_DATA_NOT_FOUND Then
   mCGridEx.Rebind
   LoadData = True
   Call GetResMsg(0, GetMsg(No_Data_Found), , vbInformation, MSG_TITLE_INFORMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, RET_MSG)
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, ROW_COUNT)
Rowcount = val(sData)
ReDim pData(CONST_COL_COUNT - 1) As String

For i = 0 To Rowcount - 1
 
   pData(CONST_BUDGET_YEAR) = SASDGetValue_Array(gSaSc, rcode, "BUDGET_YEAR", i)
   pData(CONST_TIMES_NO) = SASDGetValue_Array(gSaSc, rcode, "TIMES_NO", i)
   pData(CONST_DOH_NO) = Format_Machine(SASDGetValue_Array(gSaSc, rcode, "DOH_NO", i), True)
   pData(CONST_DOH_NAME) = SASDGetValue_Array(gSaSc, rcode, "DOH_NAME", i)
   pData(CONST_VALUE_FINANCE_MINISTRY) = Format_Number(SASDGetValue_Array(gSaSc, rcode, "VALUE_FINANCE_MINISTRY", i), 2, True)
   pData(CONST_DOH_ID) = SASDGetValue_Array(gSaSc, rcode, "DOH_ID", i)
   pData(CONST_APPROVE_ID) = SASDGetValue_Array(gSaSc, rcode, "APPROVE_ID", i)
   pData(CONST_JN2_ID) = SASDGetValue_Array(gSaSc, rcode, "JN2_ID", i)
   pData(CONST_FLAG_HAVE_DIS) = SASDGetValue_Array(gSaSc, rcode, "FLAG_HAVE_DIS", i)
   pData(CONST_LAST_EST_PRICE_MIN) = SASDGetValue_Array(gSaSc, rcode, "LAST_EST_PRICE_MIN", i)
   pData(CONST_PRESENT_VALUE) = Format_Number(SASDGetValue_Array(gSaSc, rcode, "PRESENT_VALUE", i), 2, True)
   mCArray.Add pData
  
Next

ChkSelect.value = vbUnchecked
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

Private Sub cmdOk_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If CheckedCount <= 0 Then
      Call MsgBox("กรุณาเลือกรายการที่ต้องการอย่างน้อย 1 รายการ", vbOK + vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   
   mSelectedIndex = grdEX.Row
   mDialogResult = vbOK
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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim ErrCode As Long
If Not ValidateData Then GoTo BEFORE_EXIT
If Not LoadData(ErrCode) Then Call CHECK_ENABLED_UI(Me, False, cmdExit.name): GoTo BEFORE_EXIT
If grdEX.enabled Then
   mLock.UnlockUI
   If grdEX.ItemCount > 0 Then
      grdEX.SetFocus
      grdEX.Row = 1
      cmdOK.enabled = True
   Else
      cmdOK.enabled = False
      If Trim$(txtYear.Text) <> "" Then
         txtYear.SetFocus
      ElseIf Trim$(txtTime.Text) <> "" Then
         txtTime.SetFocus
      End If
   End If
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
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

Private Sub Form_Load()
On Error GoTo ErrHandle
Set mLock = New clsLockUI
Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call InitForm_Style(Me, True, True, True)
Call SET_UI
Call initGrid

Call ClearTextBox
cmdOK.enabled = False
mDialogResult = vbCancel
   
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

Private Sub SET_UI()
On Error GoTo ErrHandle

Call CenterForm(Me)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SET_UI")
   Err.Raise gErrhandler.LastErrNo, "SET_UI", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle

Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Call Grid_Init_Default(grdEX, False, True, True)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "เลือก", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบประมาณ", 3, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ครั้งที่", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 4, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อเครื่องจักรกล", 4, jgexAlignLeft)
If mDISPOSAL_METHOD_ID = gConstDISPOSAL_METHOD_ID_1 Then  ' เฉพาะขายทอดตลาด
   If gCurrBudgetEquipType = gBudgetEquipType.Gov_Code Then
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาประเมินตามสภาพที่เป็นจริง ที่ได้รับอนุมัติ", 4, jgexAlignRight)
      m_TotalWidth = 18
   Else
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาประเมินตามสภาพที่เป็นจริง ที่ได้รับอนุมัติ", 0, jgexAlignCenter, , , False)
      m_TotalWidth = 12
   End If
Else
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาประเมินตามสภาพที่เป็นจริง ที่ได้รับอนุมัติ", 0, jgexAlignCenter, , , False)
   m_TotalWidth = 12
End If
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "DOH_ID", 0, jgexAlignLeft, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "APPROVE_ID", 0, jgexAlignCenter, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "JN2_ID", 0, jgexAlignLeft, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "FLAG_HAVE_DIS", 0, jgexAlignLeft, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "LAST_EST_PRICE_MIN", 0, jgexAlignLeft, , , False)
If mDISPOSAL_METHOD_ID = gConstDISPOSAL_METHOD_ID_1 Then  ' เฉพาะขายทอดตลาด
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาประเมินตามสภาพที่เป็นจริง ที่ได้รับอนุมัติ", 4, jgexAlignRight)
      m_TotalWidth = 18
   Else
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาประเมินตามสภาพที่เป็นจริง ที่ได้รับอนุมัติ", 0, jgexAlignCenter, , , False)
      m_TotalWidth = 12
   End If
Else
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาประเมินตามสภาพที่เป็นจริง ที่ได้รับอนุมัติ", 0, jgexAlignCenter, , , False)
   m_TotalWidth = 12
End If

Call CrateGrid(grdEX, m_GXColumns, m_TotalWidth)
Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray
Call mCArray.init(CONST_COL_COUNT)
Call mCGridEx.InitObject(grdEX, mCArray, , False)

grdEX.AllowEdit = True
mCGridEx.AutoSortColumn = False
mCGridEx.NotColumnResize = True
  

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ClearTextBox()
On Error GoTo ErrHandle
Dim obj As control
            
   For Each obj In Controls
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
   Next

Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearTextBox")
   Err.Raise gErrhandler.LastErrNo, "ClearTextBox", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
If Not mLock Is Nothing Then Set mLock = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub


Private Sub grdEX_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

If KeyCode = vbKeyReturn Then
   KeyCode = 0
   mLock.UnlockUI
   Call cmdOk_Click
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdEX_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtTime_Change()
On Error GoTo ErrHandle

If mCArray.ItemCount > 0 Then
   ChkSelect.value = vbUnchecked
   mCArray.Clear
   mCGridEx.DataClear
   mCGridEx.Rebind
   cmdOK.enabled = False
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtTime_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtTime_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtTime)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtTime_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtTime_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtYear_Change()
On Error GoTo ErrHandle

If mCArray.ItemCount > 0 Then
   ChkSelect.value = vbUnchecked
   mCArray.Clear
   mCGridEx.DataClear
   mCGridEx.Rebind
   cmdOK.enabled = False
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtYear)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtYear_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub ChkSelect_Click()
   On Error Resume Next
   If ChkSelect.tag = "*" Then Exit Sub
   If ChkSelect.value Then
      Call ListCheckBox(-1)
   Else
      Call ListCheckBox(0)
   End If
End Sub

Private Sub ListCheckBox(ByVal mCase As Integer)
On Error Resume Next
Dim i As Long
  For i = 1 To mCArray.ItemCount
     mCArray.data(i, CONST_CHKBOX) = mCase
  Next
  mCGridEx.Rebind
End Sub

Private Sub grdEX_Change()
   On Error Resume Next
   Call CheckGrid
End Sub

Private Sub CheckGrid()
On Error Resume Next
Dim i As Long
Dim lSum As Long
   
   For i = 1 To grdEX.ItemCount
     If i = grdEX.RowIndex(grdEX.Row) Then
          If val(grdEX.value(CONST_CHKBOX + 1)) <> 0 Then
             lSum = lSum + 1
          End If
     Else
         If val(mCArray.data(i, CONST_CHKBOX)) <> 0 Then
            lSum = lSum + 1
         End If
     End If
   Next
   
   ChkSelect.tag = "*"
   If lSum = grdEX.ItemCount Then
      ChkSelect.value = 1
   Else
      ChkSelect.value = 0
   End If
   ChkSelect.tag = ""
End Sub

