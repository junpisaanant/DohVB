VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS723 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาเอกสาร พ.1-04"
   ClientHeight    =   6210
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7500
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6210
   ScaleWidth      =   7500
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      ForeColor       =   &H00000000&
      Height          =   1425
      Left            =   60
      TabIndex        =   13
      Top             =   60
      Width           =   7365
      Begin VB.OptionButton optPAY_STATUS 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ทั้งหมด"
         Height          =   345
         Index           =   2
         Left            =   4080
         TabIndex        =   7
         Top             =   1020
         Width           =   1065
      End
      Begin VB.OptionButton optPAY_STATUS 
         BackColor       =   &H00FFFFFF&
         Caption         =   "จ่ายครบแล้ว"
         Height          =   345
         Index           =   1
         Left            =   2790
         TabIndex        =   6
         Top             =   1020
         Width           =   1245
      End
      Begin VB.OptionButton optPAY_STATUS 
         BackColor       =   &H00FFFFFF&
         Caption         =   "รอจ่าย"
         Height          =   345
         Index           =   0
         Left            =   1920
         TabIndex        =   5
         Top             =   1020
         Width           =   825
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   0
         Left            =   1920
         TabIndex        =   1
         Top             =   645
         Width           =   1185
         _ExtentX        =   2090
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtF104_no 
         Height          =   315
         Left            =   1920
         TabIndex        =   0
         Top             =   240
         Width           =   1605
         _ExtentX        =   2831
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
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
      Begin VB.CommandButton cmdDate 
         Height          =   330
         Index           =   1
         Left            =   5040
         Style           =   1  'Graphical
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   645
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   0
         Left            =   3150
         Style           =   1  'Graphical
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   645
         Width           =   375
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   345
         Left            =   5805
         TabIndex        =   9
         Top             =   645
         Width           =   1335
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   360
         Left            =   5805
         TabIndex        =   8
         Top             =   210
         Width           =   1335
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   1
         Left            =   3825
         TabIndex        =   3
         Top             =   660
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "สถานะ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1335
         TabIndex        =   17
         Top             =   1050
         Width           =   465
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3585
         TabIndex        =   16
         Top             =   690
         Width           =   180
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่จัดทำ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1140
         TabIndex        =   15
         Top             =   660
         Width           =   690
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ใบเบิก - จ่ายอะไหล่เลขที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   150
         TabIndex        =   14
         Top             =   285
         Width           =   1695
      End
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   60
      TabIndex        =   10
      Top             =   5760
      Width           =   1230
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   6210
      TabIndex        =   11
      Top             =   5745
      Width           =   1230
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4140
      Left            =   60
      TabIndex        =   12
      Top             =   1515
      Width           =   7335
      _ExtentX        =   12938
      _ExtentY        =   7303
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
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS723.frx":0000
      FormatStyle(2)  =   "frmEMSS723.frx":015C
      FormatStyle(3)  =   "frmEMSS723.frx":020C
      FormatStyle(4)  =   "frmEMSS723.frx":02C0
      FormatStyle(5)  =   "frmEMSS723.frx":0398
      FormatStyle(6)  =   "frmEMSS723.frx":0450
      ImageCount      =   0
      PrinterProperties=   "frmEMSS723.frx":0530
   End
End
Attribute VB_Name = "frmEMSS723"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public mLogin As Boolean
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS723"
Private Const FORM_TITLE = "ค้นหาเอกสาร พ. 1-04"
Private Const SCREEN_ID = "EMSS723"
Private Const CONST_COL_COUNT = 10
Private Const CONST_F104_ID = 0
Private Const CONST_F104_NO = 1
Private Const CONST_F104_DATE = 2
Private Const CONST_D0C_STATUS = 3
Private Const CONST_BUDGET_YEAR = 4
Private Const CONST_FLAG_SAME_ORG = 5
Private Const CONST_FLAG_FOR_REPAIR = 6
Private Const CONST_DOC_REMARK = 7
Private Const CONST_REQ_STATUS = 8
Private Const CONST_REQ_STATUS_DESC = 9

Private Const CONST_PAY_STATUS_W As String = "W"   'รอจ่าย
Private Const CONST_PAY_STATUS_C As String = "C"   'จ่ายครบแล้ว
Private Const CONST_PAY_STATUS_A As String = "A"   'ทั้งหมด

Dim mavarData() As Variant
Dim mRowCount As Long
Private mF104_ID As Long
Private mF104_no As String
Private mF104_date As String
Private mDOC_STATUS As String
Private mFlag_Same_Org As String
Private mFlag_For_Repair As String
Private mblnCmdOK As Boolean
Private mServiceName As String

Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Private lost_focus_txtdoc_no As String
Private lost_focus_mskDateFrom As String
Private lost_focus_mskDateTo As String

Private mSERVICE_OPTION As String


Public Property Get gF104_id() As String
   gF104_id = mF104_ID
End Property

Public Property Get gF104_no() As String
   gF104_no = mF104_no
End Property

Public Property Get gF104_date() As String
   gF104_date = mF104_date
End Property

Public Property Get gDoc_status() As String
   gDoc_status = mDOC_STATUS
End Property

Public Property Get gFlag_same_org() As String
   gFlag_same_org = mFlag_Same_Org
End Property

Public Property Get gFlag_for_repair() As String
   gFlag_for_repair = mFlag_For_Repair
End Property
Public Property Get gConfirm() As Boolean
   gConfirm = mblnCmdOK
End Property

Public Property Let lSERVICE_OPTION(pData As String)
   mSERVICE_OPTION = pData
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
   txtF104_no.SetFocus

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
      
   If Choose_ToDB Then
      mblnCmdOK = True
      Me.Hide
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdChoose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function Choose_ToDB() As Boolean
On Error GoTo ErrHandle

   Choose_ToDB = False
   If Not grdData.RowCount > 0 Then GoTo BEFORE_EXIT
   mF104_ID = mCArray.Data(grdData.RowIndex(grdData.row), CONST_F104_ID)
   mF104_no = mCArray.Data(grdData.RowIndex(grdData.row), CONST_F104_NO)
   mF104_date = mCArray.Data(grdData.RowIndex(grdData.row), CONST_F104_DATE)
   mDOC_STATUS = mCArray.Data(grdData.RowIndex(grdData.row), CONST_D0C_STATUS)
   mFlag_Same_Org = mCArray.Data(grdData.RowIndex(grdData.row), CONST_FLAG_SAME_ORG)
   mFlag_For_Repair = mCArray.Data(grdData.RowIndex(grdData.row), CONST_FLAG_FOR_REPAIR)
   Choose_ToDB = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Choose_ToDB")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Sub cmdClose_Click()
On Error GoTo ErrHandle
   
   Unload Me
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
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
   If mskDate(Index).Text <> "__/__/____" Then
       If Not mLock Is Nothing Then mLock.UnlockUI
       mskDate(Index).SetFocus
   End If
   
   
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
Dim Errcode As Long
   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not Search_ToDB(Errcode) Then
      GoTo BEFORE_EXIT
   Else
      Call SaveValue
   End If
If grdData.enabled Then
   mLock.UnlockUI
   If grdData.ItemCount > 0 Then
      grdData.SetFocus
      grdData.row = 1
      cmdChoose.enabled = True
   Else
      cmdChoose.enabled = False
      txtF104_no.SetFocus
   End If
End If
   If Not mLock.LockUI Then
      Exit Sub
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

Private Sub SaveValue()
On Error GoTo ErrHandle
   
   lost_focus_txtdoc_no = Trim$(txtF104_no.Text)
   lost_focus_mskDateFrom = mskDate(0).Text
   lost_focus_mskDateTo = mskDate(1).Text
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SaveValue")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub ClearValue()
On Error GoTo ErrHandle
   
   lost_focus_txtdoc_no = ""
   lost_focus_mskDateFrom = ""
   lost_focus_mskDateTo = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearValue")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Function Search_ToDB(ByRef Errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim rcode As Long
Dim pSASD As Long
Dim lngOutCode As Long
Dim RowCount As Long
Dim sData As String
Dim sCode As String, sName As String, sHaveLike As String
Dim sS_date As String
Dim sE_date As String
Dim sPAY_STATUS As String
Dim pData() As String
Dim i As Long
Dim blnCondition As Boolean
Dim blnFlagOverLimitRows As Boolean
Dim pDataReturn() As String
Dim lngRowCount As Long, lngColCount As Long

   Search_ToDB = False
   mCArray.Clear
   mCGridEx.DataClear
   sCode = Trim$(txtF104_no.Text)
   sS_date = Trim$(mskDate(0))
   sE_date = Trim$(mskDate(1))
   
   If optPAY_STATUS(0).value Then
      sPAY_STATUS = CONST_PAY_STATUS_W
   ElseIf optPAY_STATUS(1).value Then
      sPAY_STATUS = CONST_PAY_STATUS_C
   ElseIf optPAY_STATUS(2).value Then
      sPAY_STATUS = CONST_PAY_STATUS_A
   End If
   
   blnCondition = False
   pSASD = gSASc.SASDAlloc
   If Not sCode = "" Then
      Call ReplaceStarWithPercent(sCode, sHaveLike)
      If Not SASDAddVar(gSASc, pSASD, "F104_NO", sCode) Then GoTo BEFORE_EXIT
   Else
      sHaveLike = "N"
   End If
   If Not SASDAddVar(gSASc, pSASD, "F104_NO_LIKE", sHaveLike) Then GoTo BEFORE_EXIT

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
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "PROCURE_TYPE", gProcureType.IntOrg) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", "1") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DOC_STATUS", "N") Then GoTo BEFORE_EXIT
   '16/11/2547
   '''''If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", "A") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", mSERVICE_OPTION) Then GoTo BEFORE_EXIT
   '16/11/2547
   If Not SASDAddVar(gSASc, pSASD, "PAY_STATUS", sPAY_STATUS) Then GoTo BEFORE_EXIT
   
   If Not blnCondition Then
       Call MsgBox(GetMsg(Require_Condition), vbExclamation)
       GoTo BEFORE_EXIT
   End If

   If Not CallService(gSASc, "E7_LstF104", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Get(gSASc, rcode) Then
      GoTo BEFORE_EXIT
   End If
   
   'Output Data
   sData = SASDGetValue(gSASc, rcode, ROW_COUNT)
   lngRowCount = val(sData)
   sData = SASDGetValue(gSASc, rcode, COL_COUNT)
   lngColCount = val(sData)


'   'Output Data
'   lngRowCount = SASDGetValue(gSASc, rcode, ROW_COUNT)
'   lngColCount = SASDGetValue(gSASc, rcode, COL_COUNT)
   ReDim pDataReturn(lngColCount - 1) As String
   ReDim pData(CONST_COL_COUNT - 1) As String

   For i = 0 To lngRowCount - 1
      Call GetData_Record_Array(gSASc, rcode, pDataReturn, i)
      pData(CONST_F104_ID) = pDataReturn(0)
      pData(CONST_F104_NO) = pDataReturn(1)
      pData(CONST_F104_DATE) = UserDateToThai(pDataReturn(2))
      If pDataReturn(11) = gReqStatus.Approve Then
         pData(CONST_D0C_STATUS) = "อนุมัติ"
      ElseIf pDataReturn(11) = gReqStatus.Open Then
         pData(CONST_D0C_STATUS) = "รอดำเนินการจัดซื้อ"
      ElseIf pDataReturn(11) = gReqStatus.Close Then
         pData(CONST_D0C_STATUS) = "ปิด"
      ElseIf pDataReturn(11) = gReqStatus.Procument Then
         pData(CONST_D0C_STATUS) = "อยู่ระหว่างการจัดซื้อ"
      ElseIf pDataReturn(11) = gReqStatus.Cancel Then
         pData(CONST_D0C_STATUS) = "ยกเลิก"
      ElseIf pDataReturn(11) = gReqStatus.OverOrg Then
         pData(CONST_D0C_STATUS) = "ขอเบิกข้ามหน่วยงาน"
      ElseIf pDataReturn(11) = gReqStatus.Quotation Then
         pData(CONST_D0C_STATUS) = "เปรียบเทียบราคา"
      ElseIf pDataReturn(11) = gReqStatus.Request Then
         pData(CONST_D0C_STATUS) = "ขออนุมัติวงเงิน"
      End If
      pData(CONST_BUDGET_YEAR) = pDataReturn(3)
      pData(CONST_FLAG_SAME_ORG) = pDataReturn(4)
      pData(CONST_FLAG_FOR_REPAIR) = pDataReturn(5)
      pData(CONST_DOC_REMARK) = pDataReturn(6)
      pData(CONST_REQ_STATUS) = pDataReturn(12)
      pData(CONST_REQ_STATUS_DESC) = pDataReturn(13)
      mCArray.Add pData
   Next i
   

   mCGridEx.Rebind
   Search_ToDB = True

BEFORE_EXIT:
   If Not SASDFree(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Search_ToDB")
   Err.Raise gErrhandler.LastErrNo, "Search_ToDBv", gErrhandler.LastErrMsg
End Function

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call SetButton_UI
   Me.Caption = FORM_TITLE & " [" & SCREEN_ID & "]"
   Call InitForm_Style(Me, True, True)
   Call InitGrid
   Screen.MousePointer = vbDefault
   
   With cmdDate
      .Item(0).Picture = LoadResPicture("CALENDAR", 0)
      .Item(1).Picture = LoadResPicture("CALENDAR", 0)
   End With
   mblnCmdOK = False
   mskDate(0).Text = gConstMskDate
   mskDate(1).Text = gConstMskDate
   optPAY_STATUS(0).value = True
   cmdChoose.enabled = False
   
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
   Call gErrhandler.LogError(MODULE_NAME, "SetButton_UI")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim i As Long
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

   Call Grid_Init_Default(grdData, True, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสใบเบิก - จ่ายอะไหล่", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบเบิก - จ่ายอะไหล่", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะใบเบิก", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบประมาณ", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทการขอ", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทการจัดซื้อ", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "REMARK", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะเอกสาร", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะจัดซื้อจัดจ้าง", 2, jgexAlignCenter)
   m_TotalWidth = 8

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)

   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   Call mCArray.Init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
  
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
    Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set mCArray = Nothing
   Set mCGridEx = Nothing
   Set mLock = Nothing
   Set frmEMSS723 = Nothing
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

Private Sub grdData_KeyDown(KeyCode As Integer, Shift As Integer)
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
   Call ClearValue
   Call GridRebind(0)
   optPAY_STATUS(0).value = True
   
   If cmdChoose.enabled Then
      cmdChoose.enabled = False
   End If
   
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub GridRebind(Item As Long)
On Error GoTo ErrHandle

   grdData.ItemCount = Item
   grdData.Rebind

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridRebind")
   Err.Raise gErrhandler.LastErrNo, "GridRebind", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim sCompare As Long
ValidateData = False

If ((Trim$(txtF104_no.Text) = "") And (Trim$(mskDate(0).Text) = gConstMskDate) And (Trim$(mskDate(1).Text) = gConstMskDate)) Then
   Call MsgBox(GetMsg(Missing_Data, "เพิ่มในการค้นหา"), vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   txtF104_no.SetFocus
   GoTo BEFORE_EXIT
End If

If Trim$(txtF104_no.Text) <> "" Then
   If Len(txtF104_no.Text) > 20 Then
        Call GetResMsg(0, GetMsg(Invalid_Data, "รูปแบบของเลขที่ใบเบิก-จ่าย"), , vbExclamation, MSG_TITLE_EXCLAMATION)
        mLock.UnlockUI
        txtF104_no.SetFocus
        GoTo BEFORE_EXIT
   End If
End If

If Trim$(mskDate(0).Text <> gConstMskDate) Then
   If Not Validate_Date(mskDate(0).Text, True, , Label3.Caption, , False) Then
        mLock.UnlockUI
        txtF104_no.SetFocus
        GoTo BEFORE_EXIT
   End If
End If


If Trim$(mskDate(1).Text <> gConstMskDate) Then
   
   If Not Validate_Date(mskDate(1).Text, True, , Label4.Caption, , False) Then
        mLock.UnlockUI
        txtF104_no.SetFocus
        GoTo BEFORE_EXIT
   End If
   
   If Trim$(mskDate(0).Text) = gConstMskDate Then
      Call MsgBox(GetMsg(Missing_Data, Label3.Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   sCompare = DateCompare(Trim$(mskDate(0).Text), Trim$(mskDate(1).Text))
   If sCompare < 0 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "รูปแบบข้อมูลวันที่เริ่มทำน้อยกว่าวันที่สิ้นสุดการทำ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtF104_no.SetFocus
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

Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle
Dim strTEMP As String

   If Index = 0 Then
      If lost_focus_mskDateFrom <> "" Then
         strTEMP = mskDate(0).Text
         lost_focus_mskDateFrom = ""
         mskDate(0).Text = strTEMP
      End If
   ElseIf Index = 1 Then
      If lost_focus_mskDateTo <> "" Then
         strTEMP = mskDate(1).Text
         lost_focus_mskDateTo = ""
         mskDate(1).Text = strTEMP
      End If
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDATE_GotFocus(Index As Integer)
On Error GoTo ErrHandle

Call SetHighLightMaskEdBox(mskDate(Index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
End Sub

Private Sub txtF104_no_Change()
On Error GoTo ErrHandle
   If lost_focus_txtdoc_no <> "" Then
      lost_focus_txtdoc_no = ""
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtF104_no_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtF104_no_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtF104_no)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtF104_no_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtDocNo1_GotFocus", gErrhandler.LastErrMsg
End Sub
