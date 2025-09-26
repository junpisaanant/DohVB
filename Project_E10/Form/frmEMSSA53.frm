VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSSA53 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาเอกสาร พ.1-22"
   ClientHeight    =   5925
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7725
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5925
   ScaleWidth      =   7725
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1155
      Left            =   60
      TabIndex        =   10
      Top             =   60
      Width           =   7575
      Begin VB.CheckBox chkFlag_Qualify 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ได้เลือกผู้เสนอราคาแล้ว"
         Height          =   195
         Left            =   3990
         TabIndex        =   1
         Top             =   315
         Width           =   1995
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   3015
         Style           =   1  'Graphical
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   675
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   1
         Left            =   5085
         Style           =   1  'Graphical
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   675
         Width           =   375
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   6105
         TabIndex        =   7
         Top             =   600
         Width           =   1335
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   6105
         TabIndex        =   6
         Top             =   240
         Width           =   1335
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   0
         Left            =   1965
         TabIndex        =   2
         Top             =   675
         Width           =   1035
         _ExtentX        =   1826
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   1
         Left            =   4005
         TabIndex        =   4
         Top             =   675
         Width           =   1035
         _ExtentX        =   1826
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtF122_NO 
         Height          =   315
         Left            =   1950
         TabIndex        =   0
         Top             =   270
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
         MaxLength       =   50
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
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่จัดทำ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1200
         TabIndex        =   14
         Top             =   690
         Width           =   690
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3720
         TabIndex        =   13
         Top             =   720
         Width           =   180
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ประกาศสอบราคาที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   585
         TabIndex        =   12
         Top             =   285
         Width           =   1305
      End
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   60
      TabIndex        =   9
      Top             =   5475
      Width           =   1230
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   6420
      TabIndex        =   11
      Top             =   5475
      Width           =   1230
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4110
      Left            =   60
      TabIndex        =   8
      Top             =   1275
      Width           =   7530
      _ExtentX        =   13282
      _ExtentY        =   7250
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      HideSelection   =   2
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      AllowColumnDrag =   0   'False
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
      FormatStyle(1)  =   "frmEMSSA53.frx":0000
      FormatStyle(2)  =   "frmEMSSA53.frx":015C
      FormatStyle(3)  =   "frmEMSSA53.frx":020C
      FormatStyle(4)  =   "frmEMSSA53.frx":02C0
      FormatStyle(5)  =   "frmEMSSA53.frx":0398
      FormatStyle(6)  =   "frmEMSSA53.frx":0450
      ImageCount      =   0
      PrinterProperties=   "frmEMSSA53.frx":0530
   End
End
Attribute VB_Name = "frmEMSSA53"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public mLogin As Boolean
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSSA53"
Private Const FORM_TITLE = "ค้นหาเอกสาร พ. 1-22"
Private Const SCREEN_ID = "EMSSA53"

Private Enum GCOL
   C_F122_NO
   C_F122_DATE
   
   C_REQ_TYPE_DESC
   
   C_F122_ID
   C_F101_ID
   C_F101_NO
   
   C_DOC_STATUS
   C_REQ_TYPE
   C_PROCURE_METHOD
   
   C_EXPECT_DATE
   C_EXPECT_DATE_TYPE
   
   C_COUNT
End Enum

Private mF122_ID As String
Private mF122_NO As String
Private mF122_DATE As String
Private mDOC_STATUS As String
Private mEXPECT_DATE As String
Private mEXPECT_DATE_TYPE As String
Private mPROCURE_METHOD As String
Private mF101_PROCURE_METHOD As String
Private mFLAG_QUALIFY As String
Private mSTATUS As String
Private mF101_ID As String
Private mF101_NO As String
Private mORG_ID As String

Private mbFlagForF128 As Boolean

Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Private mDialogResult As VbMsgBoxResult

'--------------- Get Properties -----------------
Public Property Get gF122_ID() As String
   gF122_ID = mF122_ID
End Property

Public Property Get gF101_ID() As String
   gF101_ID = mF101_ID
End Property

Public Property Get DialogResult() As VbMsgBoxResult
   DialogResult = mDialogResult
End Property

'--------------- Let Properties -----------------
Public Property Let lFLAG_FOR_F128(value As Boolean)
   mbFlagForF128 = value
End Property

Private Sub ClearCondition()
   On Error GoTo ErrHandle

   txtF122_NO.Text = ""
   If Not mbFlagForF128 Then
      chkFlag_Qualify.value = 0
   End If
   
   mskDate(0).Text = gConstMskDate
   mskDate(1).Text = gConstMskDate
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearCondition")
   Err.Raise gErrhandler.LastErrNo, "ClearCondition", gErrhandler.LastErrMsg
End Sub

Private Sub ClearResult()
   On Error GoTo ErrHandle

   mCArray.Clear
   mCGridEx.Rebind
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearResult")
   Err.Raise gErrhandler.LastErrNo, "ClearResult", gErrhandler.LastErrMsg
End Sub

Private Function DecodeReqType(pReqTypeCode As String) As String
On Error GoTo ErrHandle

   Select Case pReqTypeCode
      Case F101_REQ_TYPE_REC_PAY
         DecodeReqType = F101_REQ_TYPE_REC_PAY_DESC
      Case F101_REQ_TYPE_STOCK
         DecodeReqType = F101_REQ_TYPE_STOCK_DESC
      Case Else
         DecodeReqType = ""
   End Select

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeReqType")
   Err.Raise gErrhandler.LastErrNo, "DecodeReqType", gErrhandler.LastErrMsg
End Function

Private Function DecodeProcureMethod(pProcureCode As String) As String
On Error GoTo ErrHandle

   Select Case pProcureCode
      Case PROCURE_METHOD_DEAL
         DecodeProcureMethod = PROCURE_METHOD_DEAL_DESC
      Case PROCURE_METHOD_QUATATION
         DecodeProcureMethod = PROCURE_METHOD_QUATATION_DESC
   End Select

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeProcureMethod")
   Err.Raise gErrhandler.LastErrNo, "DecodeProcureMethod", gErrhandler.LastErrMsg
End Function

Private Sub InitGrid()
   On Error GoTo ErrHandle
   Dim i As Long
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, True, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประกาศสอบราคาที่", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำ", 7, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทการขอซื้อ/จ้าง", 7, jgexAlignLeft)
   
   m_TotalWidth = 20
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)

   Call mCArray.init(GCOL.C_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   Call mCGridEx.Rebind

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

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
   
   Dim pData() As String
   Dim i As Long
   Dim clsPipe As clsPipeData
   
   Dim in_ORG_ID As String
   Dim in_F122_NO As String
   Dim in_DOC_DATE_S As String
   Dim in_DOC_DATE_E As String
   Dim in_FLAG_QUALIFY As String
   Dim In_FLAG_FOR_F128 As String
   Dim in_STATUS As String
   
   in_ORG_ID = gUser.ORG_ID
   in_F122_NO = Trim$(txtF122_NO.Text)
   in_DOC_DATE_S = DateDMY2YMD(Trim$(mskDate(0).Text))
   in_DOC_DATE_E = DateDMY2YMD(Trim$(mskDate(1).Text))
   in_FLAG_QUALIFY = IIf(chkFlag_Qualify.value = 1, "Y", "N")
   In_FLAG_FOR_F128 = IIf(mbFlagForF128, "Y", "N")
   in_STATUS = mSTATUS
   
   mCArray.Clear
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "F122_NO", in_F122_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "DOC_DATE_FROM", in_DOC_DATE_S) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "DOC_DATE_TO", in_DOC_DATE_E) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "STATUS", in_STATUS) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "FLAG_QUALIFY", in_FLAG_QUALIFY) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", in_ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "FLAG_FOR_F128", In_FLAG_FOR_F128) Then GoTo BEFORE_EXIT

   'Call Service
   If Not CallService(gSaSc, "E10_LstF122", lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   lngRowCount = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT"))

   ReDim pData(GCOL.C_COUNT - 1) As String
   Set clsPipe = New clsPipeData
   
   With clsPipe
      
      If Not .init(gSaSc, ColumnPipe, lngRowCount, GCOL.C_COUNT, lngSout) Then GoTo BEFORE_EXIT
      
      Call .SetValue(GCOL.C_DOC_STATUS, "DOC_STATUS")
      Call .SetValue(GCOL.C_EXPECT_DATE, "EXPECT_DATE")
      Call .SetValue(GCOL.C_EXPECT_DATE_TYPE, "EXPECT_DATE_TYPE")
      Call .SetValue(GCOL.C_F101_ID, "F101_ID")
      Call .SetValue(GCOL.C_F101_NO, "F101_NO")
      Call .SetValue(GCOL.C_F122_DATE, "F122_DATE")
      Call .SetValue(GCOL.C_F122_ID, "F122_ID")
      Call .SetValue(GCOL.C_F122_NO, "F122_NO")
      Call .SetValue(GCOL.C_PROCURE_METHOD, "PROCURE_METHOD")
      Call .SetValue(GCOL.C_REQ_TYPE, "REQ_TYPE")
      
      For i = 1 To lngRowCount
         pData(GCOL.C_DOC_STATUS) = .GetValue(GCOL.C_DOC_STATUS)
         pData(GCOL.C_EXPECT_DATE) = .GetValue(GCOL.C_EXPECT_DATE)
         pData(GCOL.C_EXPECT_DATE_TYPE) = .GetValue(GCOL.C_EXPECT_DATE_TYPE)
         pData(GCOL.C_F101_ID) = .GetValue(GCOL.C_F101_ID)
         pData(GCOL.C_F101_NO) = .GetValue(GCOL.C_F101_NO)
         pData(GCOL.C_F122_DATE) = ThaiDate(.GetValue(GCOL.C_F122_DATE), , True)
         pData(GCOL.C_F122_ID) = .GetValue(GCOL.C_F122_ID)
         pData(GCOL.C_F122_NO) = .GetValue(GCOL.C_F122_NO)
         pData(GCOL.C_PROCURE_METHOD) = DecodeProcureMethod(.GetValue(GCOL.C_PROCURE_METHOD))
         
         pData(GCOL.C_REQ_TYPE) = .GetValue(GCOL.C_REQ_TYPE)
         pData(GCOL.C_REQ_TYPE_DESC) = DecodeReqType(pData(GCOL.C_REQ_TYPE))
         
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

Private Sub SelectResult()
   On Error GoTo ErrHandle
   Dim iRowSelect As Long: iRowSelect = grdData.RowIndex(grdData.row)

   If mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   
   mF122_ID = mCArray(iRowSelect, GCOL.C_F122_ID)
   mF122_NO = mCArray(iRowSelect, GCOL.C_F122_NO)
   mF122_DATE = mCArray(iRowSelect, GCOL.C_F122_DATE)
   mPROCURE_METHOD = mCArray(iRowSelect, GCOL.C_PROCURE_METHOD)
   mDOC_STATUS = mCArray(iRowSelect, GCOL.C_DOC_STATUS)
   mF101_ID = mCArray(iRowSelect, GCOL.C_F101_ID)
   mF101_NO = mCArray(iRowSelect, GCOL.C_F101_NO)
   mEXPECT_DATE = mCArray(iRowSelect, GCOL.C_EXPECT_DATE)
   mEXPECT_DATE_TYPE = mCArray(iRowSelect, GCOL.C_EXPECT_DATE_TYPE)
   
   mDialogResult = vbOK
   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectResult")
   Err.Raise gErrhandler.LastErrNo, "SelectResult", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode(enScrMode As Enum_ScrMode)
   On Error GoTo ErrHandle

   Select Case enScrMode
      Case Initial
         grdData.Enabled = False
         cmdSelect.Enabled = False
      Case Ready
         grdData.Enabled = True
         cmdSelect.Enabled = True
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Function Validate_Data() As Boolean
   On Error GoTo ErrHandle
   
   Validate_Data = False

   If (Trim$(txtF122_NO.Text) = "" And Trim$(mskDate(0).Text) = gConstMskDate And Trim$(mskDate(1).Text) = gConstMskDate) And (Not (chkFlag_Qualify.value = vbChecked)) Then
      Call MsgBox(GetMsg(Require_Condition), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      With txtF122_NO
         If .Visible And .Enabled Then .SetFocus
      End With
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(0).Text, , , "วันที่จัดทำ", , False) Then
      mLock.UnlockUI
      With mskDate(0)
         If .Visible And .Enabled Then .SetFocus
      End With
      GoTo BEFORE_EXIT
   End If
   If Not Validate_Date(mskDate(1).Text, , , "วันที่ถึง", , False) Then
      mLock.UnlockUI
      With mskDate(1)
         If .Visible And .Enabled Then .SetFocus
      End With
      GoTo BEFORE_EXIT
   End If
   
   Dim enErrorType As Enum_ErrorType
   If Not AccValidate_Date_FromTo_Ex(mskDate(0), mskDate(1), "วันที่จัดทำ", "วันที่ถึง", False, False, False, enErrorType) Then
      mLock.UnlockUI
      Select Case enErrorType
         Case Enum_ErrorType.ERR_TYPE_FROM
            With mskDate(0)
              If .Visible And .Enabled Then .SetFocus
            End With
         Case Enum_ErrorType.ERR_TYPE_TO
            With mskDate(1)
              If .Visible And .Enabled Then .SetFocus
            End With
      End Select
      GoTo BEFORE_EXIT
   End If
   
   Validate_Data = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Data")
   Err.Raise gErrhandler.LastErrNo, "Validate_Data", gErrhandler.LastErrMsg
End Function

Private Sub Condition_Change()
   On Error GoTo ErrHandle

   Call ClearResult
   Call SetLocalMode(Initial)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Condition_Change")
   Err.Raise gErrhandler.LastErrNo, "Condition_Change", gErrhandler.LastErrMsg
End Sub

'-------------------------------------------------------------------------------------------------
'                                           Form_Event
'-------------------------------------------------------------------------------------------------
Private Sub Form_Load()
   On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Me.Caption = FORM_TITLE & " [" & SCREEN_ID & "]"
   
   Call InitForm_Style(Me, True, True)
   Call CenterForm(Me)
   Call InitGrid
   
   mDialogResult = vbCancel
   
   If mbFlagForF128 Then
      chkFlag_Qualify.value = 1
      chkFlag_Qualify.Enabled = False
   End If

   cmdDate(0).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(1).Picture = LoadResPicture("CALENDAR", 0)
   
   Call SetLocalMode(Initial)
   
   mLock.UnlockUI
   With txtF122_NO
      If .Visible And .Enabled Then .SetFocus
   End With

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
   If Not frmEMSSA53 Is Nothing Then Set frmEMSSA53 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkFlag_Qualify_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Condition_Change

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkFlag_Qualify_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'-------------------------------------------------------------------------------------------------
'                                           Command_Button_Event
'-------------------------------------------------------------------------------------------------
Private Sub cmdCancel_Click()
   On Error GoTo ErrHandle
 
   Call ClearCondition
   Call ClearResult
   
   Call SetLocalMode(Initial)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClose_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   mDialogResult = vbCancel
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

Private Sub cmdDate_Click(Index As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate(Index))
   With mskDate(Index)
      If .Visible And .Enabled Then .SetFocus
   End With
   
   Call Condition_Change

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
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
   
   If Not Validate_Data Then GoTo BEFORE_EXIT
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

   Call SelectResult
   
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

'------------------------------------------------------------------------------------------------
'                                           Grid_Event
'------------------------------------------------------------------------------------------------
Private Sub grdData_DblClick()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SelectResult
   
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

   If KeyCode <> vbKeyReturn Then GoTo BEFORE_EXIT
   
   Call SelectResult

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_Change(Index As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Condition_Change

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_GotFocus(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SetHighLightMaskEdBox(mskDate(Index))

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtF122_NO_Change()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Condition_Change

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtF122_NO_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
