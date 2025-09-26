VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSSD13s 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาเลขที่ประกาศ"
   ClientHeight    =   5340
   ClientLeft      =   3390
   ClientTop       =   2355
   ClientWidth     =   8385
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5340
   ScaleWidth      =   8385
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1155
      Left            =   60
      TabIndex        =   6
      Top             =   120
      Width           =   8235
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   375
         Left            =   6720
         TabIndex        =   2
         Top             =   240
         Width           =   1335
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   375
         Left            =   6720
         TabIndex        =   3
         Top             =   645
         Width           =   1335
      End
      Begin EMS.SmartTextBox txtDocNo 
         Height          =   315
         Left            =   4920
         TabIndex        =   1
         Top             =   435
         Width           =   1425
         _ExtentX        =   2514
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
         MaxValue        =   0
         MaxLength       =   40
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
      Begin EMS.SmartTextBox txtBudgetYear 
         Height          =   315
         Left            =   2025
         TabIndex        =   0
         Top             =   450
         Width           =   705
         _ExtentX        =   1244
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
         InputStyle      =   1
         MaxValue        =   0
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
         Caption         =   "ประจำปีงบประมาณ "
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   585
         TabIndex        =   9
         Top             =   495
         Width           =   1350
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่ประกาศ "
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3855
         TabIndex        =   8
         Top             =   480
         Width           =   975
      End
   End
   Begin VB.CommandButton cmdSelect 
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
      TabIndex        =   7
      Top             =   4860
      Width           =   1230
   End
   Begin GridEX20.GridEX grdData 
      Height          =   3465
      Left            =   60
      TabIndex        =   4
      Top             =   1335
      Width           =   8205
      _ExtentX        =   14473
      _ExtentY        =   6112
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
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSSD13s.frx":0000
      FormatStyle(2)  =   "frmEMSSD13s.frx":015C
      FormatStyle(3)  =   "frmEMSSD13s.frx":020C
      FormatStyle(4)  =   "frmEMSSD13s.frx":02C0
      FormatStyle(5)  =   "frmEMSSD13s.frx":0398
      FormatStyle(6)  =   "frmEMSSD13s.frx":0450
      ImageCount      =   0
      PrinterProperties=   "frmEMSSD13s.frx":0530
   End
End
Attribute VB_Name = "frmEMSSD13s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSSD13s"
Private Const TITLE_NAME = "ค้นหาเลขที่ประกาศ"
Private Const SCREEN_ID = "EMSSD06s"

Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Private iMode As Enum_ScrMode

Private mDlgResult As VbMsgBoxResult
Private Enum GCOL
   C_BUDGET_YEAR = 0
   C_DOC_NO
   C_DOC_DATE
   C_DOC_STATUS
   
   C_CREATE_USER
   C_CREATE_DATETIME
   C_UPDATE_USER
   C_UPDATE_DATETIME
   
   '----- Hidden
   C_SURVEY_DISPOSAL_ID
   C_ORG_ID
   C_ORG_CODE
   C_ORG_SUBCODE
   C_ORG_NAME
   C_BUDGET_TYPE
   C_DISPOSAL_METHOD_ID
   C_DISPOSAL_METHOD_CODE
   C_DISPOSAL_METHOD_NAME
   
   C_BID_TYPE
   
   C_COUNT
End Enum

Private s_ORG_ID As String
Private s_BUDGET_TYPE As String
Private s_BUDGET_YEAR As String
Private s_DOC_NO As String
Private s_DOC_STATUS As String
Private s_DOC_DATE As String
Private s_DISPOSAL_ID As String
Private s_CREATE_USER As String
Private s_CREATE_DATETIME As String
Private s_UPDATE_USER As String
Private s_UPDATE_DATETIME As String

Private m_strDisposalMethodID As String
Private m_strOtherDis As Boolean
Private m_strDocStatus As String
Private m_strServiceOption As String

'----- Input Properties
Public Property Let in_SERVICE_OPTION(ByVal strValue As String)
   m_strServiceOption = strValue
End Property

Public Property Let in_DOC_STATUS(pData As String)
   m_strDocStatus = pData
End Property

Public Property Let in_OTHER_DIS(pData As Boolean)
   m_strOtherDis = pData
End Property

Public Property Let in_DISPOSAL_METHOD_ID(pData As String)
   m_strDisposalMethodID = pData
End Property

'----- Output Properties
Public Property Get gPopupResult() As VbMsgBoxResult
   gPopupResult = mDlgResult
End Property

Public Property Get gDISPOSAL_ID() As String
   gDISPOSAL_ID = s_DISPOSAL_ID
End Property

Public Property Get gORG_ID() As String
   gORG_ID = s_ORG_ID
End Property

Public Property Get gBUDGET_TYPE() As String
   gBUDGET_TYPE = s_BUDGET_TYPE
End Property

Public Property Get gBUDGET_YEAR() As String
   gBUDGET_YEAR = s_BUDGET_YEAR
End Property

Public Property Get gDOC_STATUS() As String
   gDOC_STATUS = s_DOC_STATUS
End Property

Public Property Get gDOC_NO() As String
   gDOC_NO = s_DOC_NO
End Property

Public Property Get gDOC_DATE() As String
   gDOC_DATE = s_DOC_DATE
End Property



Private Sub ClearResult()
On Error GoTo ErrHandle

   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEx.Rebind
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearResult")
   Err.Raise gErrhandler.LastErrNo, "ClearResult", gErrhandler.LastErrMsg
End Sub

Private Sub ClearScreen()
On Error GoTo ErrHandle

   txtBudgetYear.Text = ""
   txtDocNo.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearScreen")
   Err.Raise gErrhandler.LastErrNo, "ClearScreen", gErrhandler.LastErrMsg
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

Private Sub FillData()
   On Error GoTo ErrHandle
   Dim iRow As Long
   
   iRow = grdData.RowIndex(grdData.Row)
   
   s_ORG_ID = Trim$(mCArray(iRow, GCOL.C_ORG_ID))
   s_BUDGET_YEAR = Trim$(mCArray(iRow, GCOL.C_BUDGET_TYPE))
   s_BUDGET_YEAR = Trim$(mCArray(iRow, GCOL.C_BUDGET_YEAR))
   s_DOC_NO = Trim$(mCArray(iRow, GCOL.C_DOC_NO))
   s_DOC_DATE = Trim$(mCArray(iRow, GCOL.C_DOC_DATE))
   s_DISPOSAL_ID = Trim$(mCArray(iRow, GCOL.C_SURVEY_DISPOSAL_ID))
   s_CREATE_USER = Trim$(mCArray(iRow, GCOL.C_CREATE_USER))
   s_CREATE_DATETIME = Trim$(mCArray(iRow, GCOL.C_CREATE_DATETIME))
   s_UPDATE_USER = Trim$(mCArray(iRow, GCOL.C_UPDATE_USER))
   s_UPDATE_DATETIME = Trim$(mCArray(iRow, GCOL.C_UPDATE_DATETIME))
   s_DOC_STATUS = Trim$(mCArray(iRow, GCOL.C_DOC_STATUS))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData")
   Err.Raise gErrhandler.LastErrNo, "FillData", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid()
   On Error GoTo ErrHandle
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบประมาณ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "<<< untitled >>>", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้สร้าง", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่สร้าง", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้แก้ไข", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่แก้ไข", 4, jgexAlignCenter)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "DISPOSAL_ID", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "P126", 0, jgexAlignLeft, , , False)
   
   m_TotalWidth = 18
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(GCOL.C_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   
   grdData.Columns(2) = IIf(m_strOtherDis, "เลขที่บันทึก", "เลขที่ประกาศ")
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function LoadData() As Boolean
   On Error GoTo ErrHandle
   Dim lngSin As Long
   Dim lngSout As Long
   Dim lngRowCount As Long
   Dim mServiceName As String
   
   Dim cls As clsPipeData
   Dim pData() As String
   Dim i As Long
   
   Dim sBudgetYear As String
   Dim sDocNo As String
   
   LoadData = False
   
   mCArray.Clear
   
   '--- Precondition
   sBudgetYear = Trim$(txtBudgetYear.Text)
   sDocNo = Trim$(txtDocNo.Text)
   
   '--- Call Service !!!
   mServiceName = "E13_LstSurveyDisposal"
   
   lngSin = gSaSc.SASDAlloc
   If Not modUtil.SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "SERVICE_OPTION", m_strServiceOption) Then GoTo BEFORE_EXIT
   
   If Not modUtil.SASDAddVar(gSaSc, lngSin, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, lngSin, "DISPOSAL_METHOD_ID", m_strDisposalMethodID) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   
   If sBudgetYear <> "" Then
      If Not modUtil.SASDAddVar(gSaSc, lngSin, "BUDGET_YEAR", sBudgetYear) Then GoTo BEFORE_EXIT
   End If
   If Trim$(txtDocNo.Text) <> "" Then
      If Not modUtil.SASDAddVar(gSaSc, lngSin, "DOC_NO", sDocNo) Then GoTo BEFORE_EXIT
   End If
   
   If Not modUtil.SASDAddVar(gSaSc, lngSin, "DOC_STATUS", m_strDocStatus) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, mServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   lngRowCount = val(SASDGetValue(gSaSc, lngSout, ROW_COUNT))
   If lngRowCount = 0 Then GoTo BEFORE_EXIT
   
   '--- Load Result
   ReDim pData(GCOL.C_COUNT) As String
   Set cls = New clsPipeData
   With cls
      
      If Not .init(gSaSc, ColumnPipe, lngRowCount, GCOL.C_COUNT, lngSout) Then GoTo BEFORE_EXIT
      
      Call .SetValue(GCOL.C_SURVEY_DISPOSAL_ID, "SURVEY_DISPOSAL_ID")
      Call .SetValue(GCOL.C_ORG_ID, "ORG_ID")
      Call .SetValue(GCOL.C_ORG_CODE, "ORG_CODE")
      Call .SetValue(GCOL.C_ORG_SUBCODE, "ORG_SUBCODE")
      Call .SetValue(GCOL.C_ORG_NAME, "ORG_NAME")
      Call .SetValue(GCOL.C_BUDGET_TYPE, "BUDGET_TYPE")
      Call .SetValue(GCOL.C_DISPOSAL_METHOD_ID, "DISPOSAL_METHOD_ID")
      Call .SetValue(GCOL.C_DISPOSAL_METHOD_CODE, "DISPOSAL_METHOD_CODE")
      Call .SetValue(GCOL.C_DISPOSAL_METHOD_NAME, "DISPOSAL_METHOD_NAME")
      Call .SetValue(GCOL.C_DOC_NO, "DOC_NO")
      Call .SetValue(GCOL.C_DOC_DATE, "DOC_DATE")
      Call .SetValue(GCOL.C_BUDGET_YEAR, "BUDGET_YEAR")
      Call .SetValue(GCOL.C_BID_TYPE, "BID_TYPE")
      Call .SetValue(GCOL.C_DOC_STATUS, "DOC_STATUS")
      Call .SetValue(GCOL.C_CREATE_USER, "CREATE_USER")
      Call .SetValue(GCOL.C_CREATE_DATETIME, "CREATE_DATETIME")
      Call .SetValue(GCOL.C_UPDATE_USER, "UPDATE_USER")
      Call .SetValue(GCOL.C_UPDATE_DATETIME, "UPDATE_DATETIME")
      
      For i = 1 To lngRowCount
      
         pData(GCOL.C_SURVEY_DISPOSAL_ID) = .GetValue(GCOL.C_SURVEY_DISPOSAL_ID)
         pData(GCOL.C_ORG_ID) = .GetValue(GCOL.C_ORG_ID)
         pData(GCOL.C_ORG_CODE) = .GetValue(GCOL.C_ORG_CODE)
         pData(GCOL.C_ORG_SUBCODE) = .GetValue(GCOL.C_ORG_SUBCODE)
         pData(GCOL.C_ORG_NAME) = .GetValue(GCOL.C_ORG_NAME)
         pData(GCOL.C_BUDGET_TYPE) = .GetValue(GCOL.C_BUDGET_TYPE)
         pData(GCOL.C_DISPOSAL_METHOD_ID) = .GetValue(GCOL.C_DISPOSAL_METHOD_ID)
         pData(GCOL.C_DISPOSAL_METHOD_CODE) = .GetValue(GCOL.C_DISPOSAL_METHOD_CODE)
         pData(GCOL.C_DISPOSAL_METHOD_NAME) = .GetValue(GCOL.C_DISPOSAL_METHOD_NAME)
         pData(GCOL.C_DOC_NO) = .GetValue(GCOL.C_DOC_NO)
         pData(GCOL.C_DOC_DATE) = ThaiDate(.GetValue(GCOL.C_DOC_DATE))
         pData(GCOL.C_BUDGET_YEAR) = .GetValue(GCOL.C_BUDGET_YEAR)
         pData(GCOL.C_BID_TYPE) = .GetValue(GCOL.C_BID_TYPE)
         
         pData(GCOL.C_DOC_STATUS) = DecodeDocStatus(.GetValue(GCOL.C_DOC_STATUS))
         
         pData(GCOL.C_CREATE_USER) = .GetValue(GCOL.C_CREATE_USER)
         pData(GCOL.C_CREATE_DATETIME) = ThaiDate(.GetValue(GCOL.C_CREATE_DATETIME))
         pData(GCOL.C_UPDATE_USER) = .GetValue(GCOL.C_UPDATE_USER)
         pData(GCOL.C_UPDATE_DATETIME) = ThaiDate(.GetValue(GCOL.C_UPDATE_DATETIME))

         mCArray.Add pData
      
      Next i
   
   End With
   
   mCGridEx.Rebind
   
   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function DecodeDocStatus(value As String) As String
   On Error GoTo ErrHandle

   Select Case value
      Case "O"
         DecodeDocStatus = "สร้างประกาศ"
      Case "W"
         DecodeDocStatus = "ยกเลิกประกาศ"
      Case "C"
         DecodeDocStatus = "จบการประมูลชำระเงินแล้ว"
      Case "D"
         DecodeDocStatus = "จบการประมูล (ผู้ซื้อไม่มารับของ)"
   End Select

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeDocStatus")
   Err.Raise gErrhandler.LastErrNo, "DecodeDocStatus", gErrhandler.LastErrMsg
End Function

Private Sub SelectData()
On Error GoTo ErrHandle

   If mCArray.ItemCount > 0 Then
      mDlgResult = vbOK
      Call FillData
      Call DoExit
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectedRow")
   Err.Raise gErrhandler.LastErrNo, "SelectedRow", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode(enScrMode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case enScrMode
   
      Case Initial
         grdData.enabled = False
         cmdSelect.enabled = False
         
      Case Ready
         grdData.enabled = True
         cmdSelect.enabled = mCArray.ItemCount > 0
   
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
   On Error GoTo ErrHandle

   ValidateData = False

   If Trim$(txtBudgetYear.Text) = "" And Trim$(txtDocNo.Text) = "" Then
      Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtBudgetYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Year(txtBudgetYear, False) Then
      mLock.UnlockUI
      If txtBudgetYear.Visible And txtBudgetYear.enabled Then
         txtBudgetYear.SetFocus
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

Private Sub Form_Load()
   On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call InitForm_Style(Me, True, True, True)
   Call CenterForm(Me)
   Call InitGrid
   Call ClearScreen
   Call SetLocalMode(Initial)
   
   mDlgResult = vbCancel
   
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
   If Not mCGridEx Is Nothing Then Set mCGridEx = Nothing
   If Not mLock Is Nothing Then Set mLock = Nothing
   If Not frmEMSSD13s Is Nothing Then Set frmEMSSD13s = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Sub cmdCancel_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearScreen
   Call ClearResult
   Call SetLocalMode(Initial)
   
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
   
   mDlgResult = vbCancel
   Call DoExit

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdExit_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdSearch_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not LoadData Then GoTo BEFORE_EXIT
   
   Call SetLocalMode(Ready)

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
   Call gErrhandler.LogError(MODULE_NAME, "cmdOk_Click")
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
   Call gErrhandler.LogError(MODULE_NAME, "grdEX_DblClick")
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
   
   If KeyCode <> vbKeyReturn Then GoTo BEFORE_EXIT
   
   Call SelectData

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

Private Sub txtBudgetYear_Change()
   On Error GoTo ErrHandle
   
   Call ClearResult
   Call SetLocalMode(Initial)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearResult
   Call SetLocalMode(Initial)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
