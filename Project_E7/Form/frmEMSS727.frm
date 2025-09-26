VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS727 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาเอกสาร พ.20"
   ClientHeight    =   5925
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7695
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5925
   ScaleWidth      =   7695
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1155
      Left            =   60
      TabIndex        =   10
      Top             =   60
      Width           =   7575
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   2805
         Style           =   1  'Graphical
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   675
         Width           =   360
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   1
         Left            =   5055
         Style           =   1  'Graphical
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   675
         Width           =   360
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   330
         Left            =   6045
         TabIndex        =   5
         Top             =   270
         Width           =   1335
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   315
         Left            =   6045
         TabIndex        =   6
         Top             =   660
         Width           =   1335
      End
      Begin EMS.SmartTextBox txtF020_NO 
         Height          =   315
         Left            =   1335
         TabIndex        =   0
         Top             =   285
         Width           =   1830
         _ExtentX        =   3228
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   0
         Left            =   1320
         TabIndex        =   1
         Top             =   675
         Width           =   1440
         _ExtentX        =   2540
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
         Left            =   3570
         TabIndex        =   3
         Top             =   675
         Width           =   1440
         _ExtentX        =   2540
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่จัดทำ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   570
         TabIndex        =   13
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
         Left            =   3285
         TabIndex        =   12
         Top             =   720
         Width           =   195
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ใบเบิกเลขที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   435
         TabIndex        =   11
         Top             =   285
         Width           =   840
      End
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   60
      TabIndex        =   7
      Top             =   5490
      Width           =   1230
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   6420
      TabIndex        =   8
      Top             =   5475
      Width           =   1230
   End
   Begin GridEX20.GridEX GrdEx 
      Height          =   4110
      Left            =   75
      TabIndex        =   9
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
      FormatStyle(1)  =   "frmEMSS727.frx":0000
      FormatStyle(2)  =   "frmEMSS727.frx":015C
      FormatStyle(3)  =   "frmEMSS727.frx":020C
      FormatStyle(4)  =   "frmEMSS727.frx":02C0
      FormatStyle(5)  =   "frmEMSS727.frx":0398
      FormatStyle(6)  =   "frmEMSS727.frx":0450
      FormatStyle(7)  =   "frmEMSS727.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmEMSS727.frx":0550
   End
End
Attribute VB_Name = "frmEMSS727"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmEMSS727"
Private Const FORM_TITLE = "ค้นหาเอกสาร พ. 20"
Private Const SCREEN_ID = "EMSS727"
Public mLogin As Boolean
Private mLock As clsLockUI
Private mF020_ID As Long
Private mF020_NO As String
Private mF020_DATE As String
Private mFrom_org_id As Long
Private mFrom_org_code As String
Private mFrom_org_name As String
Private mTo_org_id As Long
Private mTo_org_code As String
Private mTo_org_name As String
Private mDOC_STATUS As String
Private mCREATE_USER As String
Private mCREATE_DATETIME As String
Private mUPDATE_USER As String
Private mUPDATE_DATETIME As String
Private mLike_f020_no As String
Private mServiceName As String
Private mblnCmdOK As Boolean
Dim mCArray As CGrdArray
Dim mCGridEx As CGridEX

Private Const CONST_COL_COUNT = 14
Private Const CONST_F020_ID = 0
Private Const CONST_F020_NO = 1
Private Const CONST_F020_DATE = 2
Private Const CONST_TO_ORG_NAME = 3
Private Const CONST_FROM_ORG_ID = 4
Private Const CONST_FROM_ORG_CODE = 5
Private Const CONST_FROM_ORG_NAME = 6
Private Const CONST_TO_ORG_ID = 7
Private Const CONST_TO_ORG_CODE = 8
Private Const CONST_Doc_Status = 9
Private Const CONST_CREATE_USER = 10
Private Const CONST_CREATE_DATETIME = 11
Private Const CONST_UPDATE_USER = 12
Private Const CONST_UPDATE_DATETIME = 13

Private mStatus As String
Private mServiceOption As String

'Dim mavarData() As Variant
'Dim mRowCount As Long
'
'Private msDoc_id As String
'Private msDoc_date As String
'Private msMoney_type As String

Public Property Let ServiceOption(sOption As String)
   mServiceOption = sOption
End Property

Public Property Get gF020_id() As String
   gF020_id = mF020_ID
End Property

Public Property Get gF020_no() As String
   gF020_no = mF020_NO
End Property

Public Property Get gF020_date() As String
   gF020_date = mF020_DATE
End Property

Public Property Get gFrom_org_id() As String
   gFrom_org_id = mFrom_org_id
End Property

Public Property Get gFrom_org_code() As Long
   gFrom_org_code = mFrom_org_code
End Property

Public Property Get gFrom_org_name() As Long
   gFrom_org_name = mFrom_org_name
End Property

Public Property Get gTo_org_id() As Long
   gTo_org_id = mTo_org_id
End Property

Public Property Get gTo_org_code() As Long
   gTo_org_code = mTo_org_code
End Property

Public Property Get gTo_org_name() As Long
   gTo_org_name = mTo_org_name
End Property

Public Property Get gDoc_status() As Long
   gDoc_status = mDOC_STATUS
End Property

Public Property Get gCREATE_USER() As Long
   gCREATE_USER = mCREATE_USER
End Property

Public Property Get gCREATE_DATETIME() As Long
   gCREATE_DATETIME = mCREATE_DATETIME
End Property

Public Property Get gUPDATE_USER() As Long
   gUPDATE_USER = mUPDATE_USER
End Property

Public Property Get gUPDATE_DATETIME() As Long
   gUPDATE_DATETIME = mUPDATE_DATETIME
End Property

Public Property Get gConfirm() As Boolean
   gConfirm = mblnCmdOK
End Property
Public Property Let lSTATUS(pData As String)
   mStatus = pData
End Property

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearField
   mCArray.Clear
   mCGridEx.DataClear
   mCGridEx.Rebind
   cmdChoose.enabled = False
   mLock.UnlockUI
   txtF020_NO.SetFocus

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

Private Sub cmdChoose_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If Choose_ToDB Then
      mblnCmdOK = True
      Me.Hide
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdChoose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
  
End Sub

Private Function Choose_ToDB() As Boolean
On Error GoTo ErrHandle
   Choose_ToDB = False
   If Not GrdEx.RowCount > 0 Then GoTo BEFORE_EXIT
   mF020_ID = mCArray.data(GrdEx.RowIndex(GrdEx.row), CONST_F020_ID)
   mF020_NO = mCArray.data(GrdEx.RowIndex(GrdEx.row), CONST_F020_NO)
   mF020_DATE = mCArray.data(GrdEx.RowIndex(GrdEx.row), CONST_F020_DATE)
'   mFrom_org_id = mCArray.data(GrdEx.RowIndex(GrdEx.Row), CONST_FROM_ORG_ID)
'   mFrom_org_code = mCArray.data(GrdEx.RowIndex(GrdEx.Row), CONST_FROM_ORG_CODE)
'   mFrom_org_name = mCArray.data(GrdEx.RowIndex(GrdEx.Row), CONST_FROM_ORG_NAME)
'   mTo_org_id = mCArray.data(GrdEx.RowIndex(GrdEx.Row), CONST_TO_ORG_ID)
'   mTo_org_code = mCArray.data(GrdEx.RowIndex(GrdEx.Row), CONST_TO_ORG_CODE)
'   mTo_org_name = mCArray.data(GrdEx.RowIndex(GrdEx.Row), CONST_TO_ORG_NAME)
'   mDoc_status = mCArray.data(GrdEx.RowIndex(GrdEx.Row), CONST_DOC_STATUS)
'   mCreate_user = mCArray.data(GrdEx.RowIndex(GrdEx.Row), CONST_CREATE_USER)
'   mCreate_datetime = mCArray.data(GrdEx.RowIndex(GrdEx.Row), CONST_CREATE_DATETIME)
'   mUpdate_user = mCArray.data(GrdEx.RowIndex(GrdEx.Row), CONST_UPDATE_USER)
'   mUpdate_datetime = mCArray.data(GrdEx.RowIndex(GrdEx.Row), CONST_UPDATE_DATETIME)
   Choose_ToDB = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Choose_ToDB")
   Err.Raise gErrhandler.LastErrNo, "Choose_ToDB", gErrhandler.LastErrMsg
End Function

Private Sub cmdClose_Click()
On Error GoTo ErrHandle
   mblnCmdOK = False
   Unload Me
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClose_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdClose_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdDate_Click(Index As Integer)
   
   Call ClickCalendar(mskDate(Index))

End Sub

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim Errcode As Long
If Not ValidateData Then GoTo BEFORE_EXIT
If Not Search_ToDB(Errcode) Then GoTo BEFORE_EXIT 'Call CHECK_ENABLED_UI(Me, False, cmdExit.Name): GoTo BEFORE_EXIT
If GrdEx.enabled Then
   mLock.UnlockUI
   If GrdEx.ItemCount > 0 Then
      GrdEx.SetFocus
      GrdEx.row = 1
      cmdChoose.enabled = True
   Else
      cmdChoose.enabled = False
      Call ClearField
      txtF020_NO.SetFocus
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

Private Sub Form_Load()
On Error GoTo ErrHandle
Set mLock = New clsLockUI
Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call SetButton_UI
   Me.Caption = FORM_TITLE & " [" & SCREEN_ID & "]"
   Call InitForm_Style(Me, True, True, True)
   Call InitGrid
   With cmdDate
      .Item(0).Picture = LoadResPicture("CALENDAR", 0)
      .Item(1).Picture = LoadResPicture("CALENDAR", 0)
   End With
   cmdChoose.enabled = False
   mskDate(0) = gConstMskDate
   mskDate(1) = gConstMskDate
   mblnCmdOK = False
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetButton_UI()
On Error GoTo ErrHandle

Call CenterForm(Me)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SET_UI")
   Err.Raise gErrhandler.LastErrNo, "SET_UI", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim sCompare As Long
ValidateData = False

If ((Trim$(txtF020_NO.Text) = "") And (Trim$(mskDate(0).Text) = gConstMskDate) And (Trim$(mskDate(1).Text) = gConstMskDate)) Then
   Call MsgBox(GetMsg(Missing_Data, "เพิ่มในการค้นหา"), vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   txtF020_NO.SetFocus
   GoTo BEFORE_EXIT
End If

If Trim$(txtF020_NO.Text) <> "" Then
   If Len(txtF020_NO.Text) > 20 Then
        Call GetResMsg(0, GetMsg(Invalid_Data, "เลขที่ใบเบิก"), , vbExclamation, MSG_TITLE_EXCLAMATION)
        mLock.UnlockUI
        txtF020_NO.Text = ""
        txtF020_NO.SetFocus
        GoTo BEFORE_EXIT
   End If
End If

If Trim$(mskDate(0).Text) <> gConstMskDate Then
   If Not Validate_Date(mskDate(0).Text, True, , Label2.Caption, , False) Then
      mLock.UnlockUI
      mskDate(0).Text = gConstMskDate
      mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
End If


If Trim$(mskDate(1).Text <> gConstMskDate) Then
   If Not Validate_Date(mskDate(1).Text, True, , Label3.Caption, , False) Then
      mLock.UnlockUI
      mskDate(1).Text = ""
      mskDate(1).SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(mskDate(0).Text) = gConstMskDate Then
      Call MsgBox(GetMsg(Missing_Data, "วันที่จัดทำ"), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If

   sCompare = DateCompare(Trim$(mskDate(0).Text), Trim$(mskDate(1).Text))
   If sCompare < 0 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "วันที่เริ่มทำน้อยกว่าวันที่สิ้นสุดการทำ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      mskDate(1).Text = gConstMskDate
      mskDate(1).SetFocus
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

Private Function Search_ToDB(ByRef Errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim pData() As String
Dim sCode As String, sName As String, sHaveLike As String
Dim sS_date As String, sE_date As String
Dim i As Long
Dim blnCondition As Boolean
Dim pDataReturn() As String
Dim lngRowCount As Long, lngColCount As Long

Search_ToDB = False
mCArray.Clear
mCGridEx.DataClear
   sCode = Trim$(txtF020_NO.Text)
   sS_date = Trim$(mskDate(0).Text)
   sE_date = Trim$(mskDate(1).Text)
   

blnCondition = False
pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not sCode = "" Then
   Call ReplaceStarWithPercent(sCode, sHaveLike)
   If Not SASDAddVar(gSASc, pSASD, "F020_NO", sCode) Then GoTo BEFORE_EXIT
Else
   sHaveLike = "N"
End If
If Not SASDAddVar(gSASc, pSASD, "F020_NO_LIKE", sHaveLike) Then GoTo BEFORE_EXIT

If Not sS_date = gConstMskDate Then
   If Not SASDAddVar(gSASc, pSASD, "S_DOC_DATE", DateDMY2YMD(sS_date)) Then GoTo BEFORE_EXIT
   
   If sE_date = gConstMskDate Then
      sE_date = sS_date
      If Not SASDAddVar(gSASc, pSASD, "E_DOC_DATE", DateDMY2YMD(sE_date)) Then GoTo BEFORE_EXIT
   End If
End If
If Not sE_date = gConstMskDate Then
   If Not SASDAddVar(gSASc, pSASD, "E_DOC_DATE", DateDMY2YMD(sE_date)) Then GoTo BEFORE_EXIT
End If
If Not sCode = "" Or Not sS_date = "" Or Not sE_date = "" Then
   blnCondition = True
End If
If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", IIf(mServiceOption <> "T", "F", "T")) Then GoTo BEFORE_EXIT

If Not SASDAddVar(gSASc, pSASD, "STATUS", mStatus) Then GoTo BEFORE_EXIT

If Not blnCondition Then
    Call MsgBox(GetMsg(Require_Condition), vbExclamation)
    GoTo BEFORE_EXIT
End If

mServiceName = "E7_LstF020"

If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT


'Check data
 If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT

'Output Data
lngRowCount = SASDGetValue(gSASc, rcode, ROW_COUNT)
lngColCount = SASDGetValue(gSASc, rcode, COL_COUNT)
ReDim pDataReturn(lngColCount - 1) As String
ReDim pData(CONST_COL_COUNT - 1) As String

For i = 0 To lngRowCount - 1
   Call GetData_Record_Array(gSASc, rcode, pDataReturn, i)
   pData(CONST_F020_ID) = pDataReturn(0)
   pData(CONST_F020_NO) = pDataReturn(1)
   pData(CONST_F020_DATE) = UserDateToThai(pDataReturn(2))
   pData(CONST_FROM_ORG_CODE) = pDataReturn(4)
   pData(CONST_FROM_ORG_NAME) = pDataReturn(5)
   pData(CONST_TO_ORG_ID) = pDataReturn(6)
   pData(CONST_TO_ORG_CODE) = pDataReturn(7)
   pData(CONST_TO_ORG_NAME) = pDataReturn(8)
   If pDataReturn(9) = gReqStatus.Approve Then
      pData(CONST_Doc_Status) = "อนุมัติ"
   ElseIf pDataReturn(9) = gReqStatus.Open Then
      pData(CONST_Doc_Status) = "รอดำเนินการจัดซื้อ"
   ElseIf pDataReturn(9) = gReqStatus.Close Then
      pData(CONST_Doc_Status) = "ปิด"
   ElseIf pDataReturn(9) = gReqStatus.Procument Then
      pData(CONST_Doc_Status) = "อยู่ระหว่างการจัดซื้อ"
   ElseIf pDataReturn(9) = gReqStatus.Cancel Then
      pData(CONST_Doc_Status) = "ยกเลิก"
   ElseIf pDataReturn(9) = gReqStatus.OverOrg Then
      pData(CONST_Doc_Status) = "ขอเบิกข้ามหน่วยงาน"
   ElseIf pDataReturn(9) = gReqStatus.Quotation Then
      pData(CONST_Doc_Status) = "เปรียบเทียบราคา"
   ElseIf pDataReturn(9) = gReqStatus.Request Then
      pData(CONST_Doc_Status) = "ขออนุมัติวงเงิน"
   End If
   pData(CONST_CREATE_USER) = pDataReturn(10)
   pData(CONST_CREATE_DATETIME) = pDataReturn(11)
   pData(CONST_UPDATE_USER) = pDataReturn(12)
   pData(CONST_UPDATE_DATETIME) = pDataReturn(13)
   
   mCArray.Add pData
Next i

'sData = gSASc.SASDGetValue(rcode, "RET_CODE")
'If val(sData) = RET_DATA_NOT_FOUND Then
'   mCGridEx.Rebind
'   Search_ToDB = True
'   Call GetResMsg(0, GetMsg(No_Data_Found), , vbInformation, MSG_TITLE_INFORMATION)
'   GoTo BEFORE_EXIT
'ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
'   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
'   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
'   GoTo BEFORE_EXIT
'End If
'
'sData = gSASc.SASDGetValue(rcode, "ROW_COUNT")
'Rowcount = val(sData)
'ReDim pData(CONST_COL_COUNT - 1) As String
'
'For i = 0 To Rowcount - 1
'
'   pData(CONST_F020_ID) = SASDGetValue_Array(gSASc, rcode, "F020_ID", i)
'   pData(CONST_F020_NO) = SASDGetValue_Array(gSASc, rcode, "F020_NO", i)
'   pData(CONST_F020_DATE) = ThaiDate(SASDGetValue_Array(gSASc, rcode, "F020_DATE", i))
'   pData(CONST_FROM_ORG_ID) = SASDGetValue_Array(gSASc, rcode, "FROM_ORG_ID", i)
'   pData(CONST_FROM_ORG_CODE) = SASDGetValue_Array(gSASc, rcode, "FROM_ORG_CODE", i)
'   pData(CONST_FROM_ORG_NAME) = SASDGetValue_Array(gSASc, rcode, "FROM_ORG_NAME", i)
'   pData(CONST_TO_ORG_ID) = SASDGetValue_Array(gSASc, rcode, "TO_ORG_ID", i)
'   pData(CONST_TO_ORG_CODE) = SASDGetValue_Array(gSASc, rcode, "TO_ORG_CODE", i)
'   pData(CONST_TO_ORG_NAME) = SASDGetValue_Array(gSASc, rcode, "TO_ORG_NAME", i)
'   pData(CONST_DOC_STATUS) = SASDGetValue_Array(gSASc, rcode, "DOC_STATUS", i)
'   pData(CONST_CREATE_USER) = SASDGetValue_Array(gSASc, rcode, "CREATE_USER", i)
'   pData(CONST_CREATE_DATETIME) = SASDGetValue_Array(gSASc, rcode, "CREATE_DATETIME", i)
'   pData(CONST_UPDATE_USER) = SASDGetValue_Array(gSASc, rcode, "UPDATE_USER", i)
'   pData(CONST_UPDATE_DATETIME) = SASDGetValue_Array(gSASc, rcode, "UPDATE_DATETIME", i)
'
'   mCArray.Add pData
'
'Next

mCGridEx.Rebind
Search_ToDB = True

Call gSASc.SASDFree(pSASD)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Search_ToDB")
   Err.Raise gErrhandler.LastErrNo, "Search_ToDB", gErrhandler.LastErrMsg
End Function



Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Call Grid_Init_Default(GrdEx, False, True, True)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสใบเบิกข้ามศูนย์เครื่องจักรกล", 0, jgexAlignLeft, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบเบิกข้ามศูนย์เครื่องจักรกล", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำ", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ถึงศูนย์เครื่องจักรกล", 3, jgexAlignLeft)
m_TotalWidth = 8
   
Call CrateGrid(GrdEx, m_GXColumns, m_TotalWidth)

Set mCGridEx = New CGridEX
Set mCArray = New CGrdArray
Call mCArray.Init(CONST_COL_COUNT)
Call mCGridEx.InitObject(GrdEx, mCArray, , False)

mCGridEx.AutoSortColumn = False
mCGridEx.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg

End Sub

Private Sub grdEX_DblClick()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
mLock.UnlockUI
Call cmdChoose_Click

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

Private Sub grdEX_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

If KeyCode = vbKeyReturn Then
   KeyCode = 0
   mLock.UnlockUI
   Call cmdChoose_Click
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

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
            
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
      If TypeOf obj Is MaskEdBox Then
         If obj.Text <> gConstMskDate Then
            obj.Text = gConstMskDate
         End If
      End If
   Next
   
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub mskDATE_GotFocus(Index As Integer)
On Error GoTo ErrHandle

Call SetHighLightMaskEdBox(mskDate(Index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "mskDate_GotFocus", gErrhandler.LastErrMsg
End Sub



Private Sub txtF020_NO_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtF020_NO)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtF020_NO_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtDocNo1_GotFocus", gErrhandler.LastErrMsg
End Sub
