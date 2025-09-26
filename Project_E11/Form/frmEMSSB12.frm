VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSSB12 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "ข้อมูลสัญญาซื้อเครื่องจักรกล"
   ClientHeight    =   5745
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   8235
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5745
   ScaleWidth      =   8235
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1455
      Left            =   30
      TabIndex        =   2
      Top             =   30
      Width           =   8145
      Begin EMS.SmartTextBox txtF101 
         Height          =   315
         Left            =   2010
         TabIndex        =   15
         Top             =   1030
         Width           =   2500
         _ExtentX        =   4419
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
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   375
         Left            =   6810
         TabIndex        =   12
         Top             =   660
         Width           =   1215
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   375
         Left            =   6810
         TabIndex        =   11
         Top             =   270
         Width           =   1215
      End
      Begin VB.CommandButton cmdDateFr 
         Height          =   300
         Left            =   3120
         Style           =   1  'Graphical
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   660
         Width           =   375
      End
      Begin VB.CommandButton cmdDateTo 
         Height          =   300
         Left            =   5970
         Style           =   1  'Graphical
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   660
         Width           =   375
      End
      Begin EMS.SmartTextBox txtF109 
         Height          =   315
         Left            =   2010
         TabIndex        =   4
         Top             =   270
         Width           =   2500
         _ExtentX        =   4419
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
      Begin MSMask.MaskEdBox mskDateFr 
         Height          =   300
         Left            =   2010
         TabIndex        =   7
         Top             =   660
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDateTo 
         Height          =   300
         Left            =   4860
         TabIndex        =   8
         Top             =   660
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label lblF101 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "อ้างอิง พ.1-01 เลขที่"
         Height          =   195
         Left            =   390
         TabIndex        =   14
         Top             =   1030
         Width           =   1545
      End
      Begin VB.Label lblDateFr 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่จัดทำ"
         Height          =   195
         Left            =   900
         TabIndex        =   10
         Top             =   660
         Width           =   1035
      End
      Begin VB.Label lblDateTo 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         Height          =   195
         Left            =   4350
         TabIndex        =   9
         Top             =   660
         Width           =   435
      End
      Begin VB.Label lblF109 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "เลขสัญญาที่"
         Height          =   195
         Left            =   90
         TabIndex        =   3
         Top             =   270
         Width           =   1845
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   6960
      TabIndex        =   1
      Top             =   5310
      Width           =   1215
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   30
      TabIndex        =   0
      Top             =   5310
      Width           =   1215
   End
   Begin GridEX20.GridEX grdData 
      Height          =   3735
      Left            =   30
      TabIndex        =   13
      Top             =   1500
      Width           =   8130
      _ExtentX        =   14340
      _ExtentY        =   6588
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
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmEMSSB12.frx":0000
      FormatStyle(2)  =   "frmEMSSB12.frx":015C
      FormatStyle(3)  =   "frmEMSSB12.frx":020C
      FormatStyle(4)  =   "frmEMSSB12.frx":02C0
      FormatStyle(5)  =   "frmEMSSB12.frx":0398
      FormatStyle(6)  =   "frmEMSSB12.frx":0450
      FormatStyle(7)  =   "frmEMSSB12.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmEMSSB12.frx":0550
   End
End
Attribute VB_Name = "frmEMSSB12"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmEMSSB12"
Private Const FORM_TITLE = "ข้อมูลบันทึกสัญญา"
Private Const SCREEN_ID = "EMSSB12"

Private f109_service As clsF109_DAO
Private f109_data As clsF109_DTO

Private mCArray As CgrdArray
Private mCGridEx As CGridEX
Private mLock As clsLockUI

Private blnConfirm As Boolean
Private blnF109 As Boolean
Private blnF128 As Boolean

Private mF109_NO As String
Private mF109_PeriodID As String
Private mTitleName As String

Private Enum GRID_DATA
   COL_F109_ORDER_NO = 0
   COL_F109_NO
   COL_F109_DATE
   COL_F101_NO
   COL_SUPPLIER_NAME
   COL_TOTAL_AMOUNT
   COL_F109_ID
   COL_COUNT
End Enum

Private Enum GRID_DATA_OPT_2
   COL_TOTAL_REC_AMT = GRID_DATA.COL_COUNT
   COL_TOT_REMAIN_AMT
   COL_PERIOD_FLAG
   COL_F109_PERIOD_ID
   COL_PERIOD_NO
   COL_COUNT
End Enum

Private Enum TYPE_UI
   ALL = 0
   Grid
End Enum

Private Enum SERVICE_OPTION
   F109 = 1
   F128
End Enum

Public Property Let SET_BLN_F109(ByVal val As Boolean)
   blnF109 = val
End Property

Public Property Let SET_BLN_F128(ByVal val As Boolean)
   blnF128 = val
End Property

Public Property Get GET_F109_NO() As String
   GET_F109_NO = mF109_NO
End Property

Public Property Get GET_F109_PERIOD_ID() As String
   GET_F109_PERIOD_ID = mF109_PeriodID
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
   
   Select Case gCurrAppPartType
      Case gAppType.App_Part_Type_E, gAppType.App_Part_Type_P
         mTitleName = FORM_TITLE & "ซื้อขายเครื่องจักรกล"
         
      Case gAppType.App_Part_Type_S
         mTitleName = FORM_TITLE & "จ้างครุภัณฑ์สำนักงาน"
   End Select
   
   Me.Caption = FORM_TITLE & " [" & Format_ScreenNo(SCREEN_ID, gCurrAppPartType) & "]"
   
   Set mCArray = New CgrdArray
   Set mCGridEx = New CGridEX
   Set f109_service = New clsF109_DAO
   Set f109_data = New clsF109_DTO
   Call InitForm_Style(Me, True, True, True)
   Call initGrid
   Call CenterForm(Me)
   Call LoadControl
   Call HaveData
   
   'blnF109 = False
   'blnF128 = False
   
   mCArray.Clear
   mCGridEx.Rebind
   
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

   Call Grid_Init_Default(grdData, False, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 10, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขสัญญาที่", 20, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำ", 15, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อ้างอิง พ.1-01 เลขที่", 20, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, IIf(gCurrAppPartType = gAppType.App_Part_Type_S, "ผู้รับจ้าง", "ผู้ขาย"), 20, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 15, jgexAlignRight)
   
   If blnF128 Then
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   End If
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   m_TotalWidth = 100
   
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   Call mCArray.init(IIf(blnF128, GRID_DATA_OPT_2.COL_COUNT, GRID_DATA.COL_COUNT))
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
   
   txtF109.tabIndex = tabIndex: tabIndex = tabIndex + 1
   txtF101.tabIndex = tabIndex: tabIndex = tabIndex + 1
   
   mskDateFr.tabIndex = tabIndex: tabIndex = tabIndex + 1
   mskDateTo.tabIndex = tabIndex: tabIndex = tabIndex + 1
   cmdDateFr.tabIndex = tabIndex: tabIndex = tabIndex + 1
   cmdDateTo.tabIndex = tabIndex: tabIndex = tabIndex + 1
   
   cmdSearch.tabIndex = tabIndex: tabIndex = tabIndex + 1
   cmdClear.tabIndex = tabIndex: tabIndex = tabIndex + 1
   
   grdData.tabIndex = tabIndex: tabIndex = tabIndex + 1
   
   cmdSelect.tabIndex = tabIndex: tabIndex = tabIndex + 1
   cmdExit.tabIndex = tabIndex: tabIndex = tabIndex + 1
   
   txtF109.maxLength = 40
   txtF109.inputStyle = eNormal
   txtF101.maxLength = 20
   txtF109.inputStyle = eNormal
   
   cmdDateFr.Picture = LoadResPicture("CALENDAR", 0)
   cmdDateTo.Picture = LoadResPicture("CALENDAR", 0)
   
   txtF109.TabStop = True
   txtF101.TabStop = True
   
   mskDateFr.TabStop = True
   mskDateTo.TabStop = True
   cmdDateFr.TabStop = True
   cmdDateTo.TabStop = True
   
   cmdSearch.TabStop = True
   cmdClear.TabStop = True
   
   cmdSelect.TabStop = True
   cmdExit.TabStop = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadControl")
   Err.Raise gErrhandler.LastErrNo, "LoadControl", gErrhandler.LastErrMsg
End Sub

Private Sub HaveData()
On Error GoTo ErrHandle

   cmdSelect.Enabled = IIf(mCArray.ItemCount > 0, True, False)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "HaveData")
   Err.Raise gErrhandler.LastErrNo, "HaveData", gErrhandler.LastErrMsg
End Sub

Private Sub GetUI()
On Error GoTo ErrHandle

   f109_data.SET_F109_NO = txtF109.Text
   f109_data.SET_F101_NO = txtF101.Text
   f109_data.SET_F109_DATE_FR = DateDMY2YMD(mskDateFr.Text)
   f109_data.SET_F109_DATE_TO = DateDMY2YMD(mskDateTo.Text)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetUI")
   Err.Raise gErrhandler.LastErrNo, "GetUI", gErrhandler.LastErrMsg
End Sub

Private Sub SetUI()
On Error GoTo ErrHandle

   Dim i As Integer
   Dim pdata() As String
   Dim tmpData() As String
   
   mCArray.Clear
   
   ReDim pdata(IIf(blnF128, GRID_DATA_OPT_2.COL_COUNT, GRID_DATA.COL_COUNT)) As String
   
   For i = 1 To f109_data.GET_F109_ARRAY_D.ItemCount
      If Not f109_data.GetRowDataDetail(DETAIL_ORDER, tmpData, i) Then Exit For
      pdata(GRID_DATA.COL_F109_ORDER_NO) = Format_Number(i, 0)
      pdata(GRID_DATA.COL_F109_NO) = tmpData(LST_F109.COL_F109_NO)
      pdata(GRID_DATA.COL_F109_DATE) = ThaiDate(tmpData(LST_F109.COL_F109_DATE))
      pdata(GRID_DATA.COL_F101_NO) = tmpData(LST_F109.COL_F101_NO)
      pdata(GRID_DATA.COL_SUPPLIER_NAME) = tmpData(LST_F109.COL_SUPPLIER_NAME)
      pdata(GRID_DATA.COL_TOTAL_AMOUNT) = Format_Number(tmpData(LST_F109.COL_TOTAL_AMT))
      pdata(GRID_DATA.COL_F109_ID) = tmpData(LST_F109.COL_F109_ID)
      
      If blnF128 Then
         pdata(GRID_DATA_OPT_2.COL_TOTAL_REC_AMT) = tmpData(LST_F109_OPT_2.COL_TOTAL_AMT_REC)
         pdata(GRID_DATA_OPT_2.COL_TOT_REMAIN_AMT) = tmpData(LST_F109_OPT_2.COL_TOTAL_AMT_REMAIN)
         pdata(GRID_DATA_OPT_2.COL_PERIOD_FLAG) = tmpData(LST_F109_OPT_2.COL_PERIOD_FLAG)
         pdata(GRID_DATA_OPT_2.COL_F109_PERIOD_ID) = tmpData(LST_F109_OPT_2.COL_F109_PERIOD_ID)
         pdata(GRID_DATA_OPT_2.COL_PERIOD_NO) = tmpData(LST_F109_OPT_2.COL_PERIOD_NO)
      End If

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

Private Sub ClearUI(Optional ByVal typeUI As TYPE_UI = ALL)
On Error GoTo ErrHandle
   
   Select Case typeUI
      Case TYPE_UI.ALL
         txtF109.Text = ""
         txtF101.Text = ""
         mskDateFr = gConstMskDate
         mskDateTo = gConstMskDate
         Call ClearUI(Grid)
         
      Case TYPE_UI.Grid
         mCArray.Clear
         mCGridEx.DataClear
         mCGridEx.Rebind
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearUI")
   Err.Raise gErrhandler.LastErrNo, "ClearUI", gErrhandler.LastErrMsg
End Sub

Private Sub mskDateFr_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If mskDateTo <> gConstMskDate Then mskDateTo = gConstMskDate
   
   If mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   
   Call ClearUI(Grid)
   Call HaveData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDateFr_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDateFr_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClickCalendar(mskDateFr)
   mskDateFr.SetFocus
   
   If mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   
   Call ClearUI(Grid)
   Call HaveData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDateFr_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDateTo_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   
   Call ClearUI(Grid)
   Call HaveData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDateTo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDateTo_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClickCalendar(mskDateTo)
   mskDateTo.SetFocus
   
   If mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   
   Call ClearUI(Grid)
   Call HaveData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDateTo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDateFr_GotFocus()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call SetHighLightMaskEdBox(mskDateFr)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDateoFr")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDateTo_GotFocus()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call SetHighLightMaskEdBox(mskDateTo)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDateTo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
   
Private Function ValidateForm() As Boolean
On Error GoTo ErrHandle
   
   ValidateForm = False
   
   If mskDateFr <> gConstMskDate Then
      If mskDateTo = gConstMskDate Then mskDateTo = mskDateFr
   End If

   If Not Validate_Date(mskDateFr.Text, False, , lblDateFr.Caption, , False) Then
      mskDateFr.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not Validate_Date(mskDateTo.Text, False, , lblDateTo.Caption, , False) Then
      mskDateTo.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not ValidateDateFromTo(mskDateFr.Text, mskDateTo.Text, lblDateFr.Caption, lblDateTo.Caption, False) Then
      mskDateFr.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   ValidateForm = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub SelectData()
On Error GoTo ErrHandle

   blnConfirm = True
   mF109_NO = mCArray.data(grdData.row, GRID_DATA.COL_F109_NO)
   
   If blnF128 Then
      mF109_PeriodID = mCArray.data(grdData.row, GRID_DATA_OPT_2.COL_F109_PERIOD_ID)
   End If
   
   Call Unload(Me)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectData")
   Err.Raise gErrhandler.LastErrNo, "SelectData", gErrhandler.LastErrMsg
End Sub

Private Sub txtF109_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   
   Call ClearUI(Grid)
   Call HaveData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtF109_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtF101_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   
   Call ClearUI(Grid)
   Call HaveData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtF101_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearUI
   Call HaveData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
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
   
   If Not ValidateForm Then GoTo BEFORE_EXIT
   
   Dim serviceOption As Integer
   
   If blnF109 Then serviceOption = SERVICE_OPTION.F109
   If blnF128 Then serviceOption = SERVICE_OPTION.F128
   
   Call GetUI
   
   If Not f109_service.LstF109(serviceOption, f109_data) Then GoTo BEFORE_EXIT
   
   Call SetUI
   Call HaveData
   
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

Private Sub grdData_DblClick()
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
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
   Call Unload(Me)
End Sub

Private Sub Form_Unload(Cancel As Integer)
   Set f109_service = Nothing
   Set f109_data = Nothing
   Set mCArray = Nothing
   Set mCGridEx = Nothing
   Set mLock = Nothing
End Sub

