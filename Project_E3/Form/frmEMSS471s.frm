VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS471s 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาเลขที่ SD7"
   ClientHeight    =   6210
   ClientLeft      =   4005
   ClientTop       =   2460
   ClientWidth     =   8385
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6210
   ScaleWidth      =   8385
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1545
      Left            =   60
      TabIndex        =   10
      Top             =   120
      Width           =   8235
      Begin VB.ComboBox CboStatus 
         Height          =   315
         Left            =   1410
         Style           =   2  'Dropdown List
         TabIndex        =   4
         Top             =   1140
         Width           =   1635
      End
      Begin VB.CommandButton cmdFind 
         Caption         =   "..."
         Height          =   315
         Left            =   5925
         TabIndex        =   16
         TabStop         =   0   'False
         Top             =   360
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   1
         Left            =   5910
         Picture         =   "frmEMSS471s.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   15
         TabStop         =   0   'False
         Top             =   750
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   0
         Left            =   2640
         Picture         =   "frmEMSS471s.frx":0700
         Style           =   1  'Graphical
         TabIndex        =   13
         TabStop         =   0   'False
         Top             =   750
         Width           =   375
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   6690
         TabIndex        =   5
         Top             =   360
         Width           =   1335
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   6690
         TabIndex        =   6
         Top             =   765
         Width           =   1335
      End
      Begin EMS.SmartTextBox txtDocNo 
         Height          =   315
         Left            =   1410
         TabIndex        =   0
         Top             =   360
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
         MaxValue        =   0
         MaxLength       =   40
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
         Height          =   285
         Index           =   0
         Left            =   1410
         TabIndex        =   2
         Top             =   780
         Width           =   1170
         _ExtentX        =   2064
         _ExtentY        =   503
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   285
         Index           =   1
         Left            =   4680
         TabIndex        =   3
         Top             =   780
         Width           =   1170
         _ExtentX        =   2064
         _ExtentY        =   503
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox MskMachine 
         Height          =   330
         Left            =   4650
         TabIndex        =   1
         Top             =   375
         Width           =   1230
         _ExtentX        =   2170
         _ExtentY        =   582
         _Version        =   393216
         MaxLength       =   12
         Mask            =   "##-####-##-#"
         PromptChar      =   "_"
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "สถานะ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   870
         TabIndex        =   18
         Top             =   1170
         Width           =   465
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเลขเครื่องจักรกล "
         ForeColor       =   &H00000000&
         Height          =   330
         Left            =   3000
         TabIndex        =   17
         Top             =   405
         Width           =   1575
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ถึงวันที่เอกสาร "
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   3570
         TabIndex        =   14
         Top             =   810
         Width           =   1065
      End
      Begin VB.Label Label15 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ตั้งแต่วันที่เอกสาร "
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   60
         TabIndex        =   12
         Top             =   780
         Width           =   1275
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่บันทึก  "
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   540
         TabIndex        =   11
         Top             =   405
         Width           =   885
      End
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   60
      TabIndex        =   8
      Top             =   5760
      Width           =   1230
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   7080
      TabIndex        =   9
      Top             =   5760
      Width           =   1230
   End
   Begin GridEX20.GridEX grdEX 
      Height          =   3705
      Left            =   60
      TabIndex        =   7
      Top             =   1920
      Width           =   8235
      _ExtentX        =   14526
      _ExtentY        =   6535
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
      Column(1)       =   "frmEMSS471s.frx":0E00
      Column(2)       =   "frmEMSS471s.frx":0F48
      Column(3)       =   "frmEMSS471s.frx":1070
      Column(4)       =   "frmEMSS471s.frx":1184
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS471s.frx":12B4
      FormatStyle(2)  =   "frmEMSS471s.frx":1410
      FormatStyle(3)  =   "frmEMSS471s.frx":14C0
      FormatStyle(4)  =   "frmEMSS471s.frx":1574
      FormatStyle(5)  =   "frmEMSS471s.frx":164C
      FormatStyle(6)  =   "frmEMSS471s.frx":1704
      ImageCount      =   0
      PrinterProperties=   "frmEMSS471s.frx":17E4
   End
End
Attribute VB_Name = "frmEMSS471s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS471s"
Private Const TITLE_NAME = "เลขที่บันทึก"
Private Const SCREEN_ID = "EMSS471s"

Private mDISPOSAL_METHOD_ID As String
Dim mCArray As CgrdArray
Dim mCGridEx As CGridEX

Private Const CONST_COL_COUNT = 13
Private Const CONST_DOC_NO = 0
Private Const CONST_DOC_DATE = 1 ' วันที่ ใบอนุมัติให้หน่วยงานอื่นซ่อมชั่วคราว
Private Const CONST_DOH_NO = 2
Private Const CONST_DOH_NAME = 3
Private Const CONST_CREATE_ORG_CODE_SCODE = 4
Private Const CONST_APPROVE_NAME = 5
Private Const CONST_CREATE_USER = 6
Private Const CONST_CREATE_DATETIME = 7
Private Const CONST_UPDATE_USER = 8
Private Const CONST_UPDATE_DATETIME = 9
Private Const CONST_REPAIR_PERM_ID = 10
Private Const CONST_CREATE_ORG_ID = 11
Private Const CONST_DOH_ID = 12

Private mServiceName As String
Private mblnCmdOK As Boolean

Private s_DOC_NO As String
Private s_ORG_ID As String
Private s_REPAIR_PERM_ID As String

Public Property Get gREPAIR_PERM_ID() As String
   gREPAIR_PERM_ID = s_REPAIR_PERM_ID
End Property

Public Property Get gDOC_NO() As String
   gDOC_NO = s_DOC_NO
End Property

Public Property Get gOrg_ID() As String
   gOrg_ID = s_ORG_ID
End Property

Public Property Get gConfirm() As Boolean
   gConfirm = mblnCmdOK
End Property

Private Sub CboStatus_Change()
On Error GoTo ErrHandle

If mCArray.ItemCount > 0 Then
   mCArray.Clear
   mCGridEx.Rebind
   cmdOK.enabled = False
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CboStatus_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub CboStatus_Click()
On Error GoTo ErrHandle

   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CboStatus_Click")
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

Call ClearTextBox
Call ClearGrid
cmdOK.enabled = False
mLock.UnlockUI
If txtDocNo.enabled Then txtDocNo.SetFocus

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

Private Sub ClearGrid()
On Error GoTo ErrHandle

   If mCArray Is Nothing Then
      GoTo BEFORE_EXIT
   End If
   If mCGridEx Is Nothing Then
      GoTo BEFORE_EXIT
   End If
   If mCArray.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If

   mCArray.Clear
   mCGridEx.Rebind
   cmdOK.enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call ClickCalendar(mskDate(Index))
If mskDate(Index).Text <> gConstMskDate Then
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

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
mblnCmdOK = False
Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   err.Raise gErrhandler.LastErrNo, "cmdExit_Click", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim sMskFormat As String
Dim Index As Long
ValidateData = False

If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
   sMskFormat = gConstMachineFormat9
Else ' นอกเงินทุน
   sMskFormat = gConstMachineFormat8
End If


If Trim$(txtDocNo.Text) = "" And Trim$(mskDate(0).Text) = gConstMskDate And _
   Trim$(mskDate(1).Text) = gConstMskDate And MskMachine.Text = sMskFormat And CboStatus.listindex = 2 Then
   
   Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   txtDocNo.SetFocus
   GoTo BEFORE_EXIT
   
End If

If Not Validate_MskMachine(MskMachine, False, "หมายเลขเครื่องจักรกล") Then
   mLock.UnlockUI
   If MskMachine.enabled Then MskMachine.SetFocus
   GoTo BEFORE_EXIT
End If

If mskDate(0).Text = gConstMskDate And mskDate(1).Text = gConstMskDate Then ValidateData = True: GoTo BEFORE_EXIT

Index = 0
If Not Validate_Date(mskDate(Index).Text, True, , "ตั้งแต่วันที่เอกสาร", , False) Then
   mLock.UnlockUI
   If mskDate(Index).enabled Then mskDate(Index).SetFocus
   GoTo BEFORE_EXIT
End If

Index = 1
If mskDate(Index).Text = gConstMskDate Then
   mskDate(Index).Text = mskDate(0).Text
End If

If Not Validate_Date(mskDate(Index).Text, True, , "ถึงวันที่เอกสาร", , False) Then
   mLock.UnlockUI
   If mskDate(Index).enabled Then mskDate(Index).SetFocus
   GoTo BEFORE_EXIT
End If

If mskDate(0).Text <> gConstMskDate And mskDate(1).Text <> gConstMskDate Then
   If DateCompare(mskDate(0).Text, mskDate(1).Text) < 0 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, , " วันที่เอกสาร ตั้งแต่ มากกว่า ถึง"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If mskDate(0).enabled Then mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
End If
ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function LoadData(ByRef Errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim sDOC_NO As String, sLikeDocNo As String
Dim sMachineNo As String, sDOC_STATUS As String
Dim sDocDateFrom As String, sDocDateTo As String
Dim out_DOC_NO As String, out_doc_date As String
Dim out_doh_no As String, out_DOH_NAME As String
Dim out_APPROVE_NAME As String, out_CREATE_ORG_CODE_SCODE As String
Dim out_CREATE_USER As String, out_CREATE_DATETIME As String
Dim out_UPDATE_USER As String, out_UPDATE_DATETIME As String
Dim out_REPAIR_PERM_ID As String, out_CREATE_ORG_ID As String
Dim out_DOH_ID As String
Dim lng_DOC_NO As Long, lng_doc_date As Long
Dim lng_doh_no As Long, lng_DOH_NAME As Long
Dim lng_APPROVE_NAME As Long, lng_CREATE_ORG_CODE_SCODE As Long
Dim lng_CREATE_USER As Long, lng_CREATE_DATETIME As Long
Dim lng_UPDATE_USER As Long, lng_UPDATE_DATETIME As Long
Dim lng_REPAIR_PERM_ID As Long, lng_CREATE_ORG_ID As Long
Dim lng_DOH_ID As Long
Dim blnEOF As Boolean
Dim blnFlagOverLimitRows As Boolean
Dim sMskFormat As String
LoadData = False
mCArray.Clear
mCGridEx.DataClear

If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
   sMskFormat = gConstMachineFormat9
Else ' นอกเงินทุน
   sMskFormat = gConstMachineFormat8
End If

sDOC_NO = Trim$(ReplaceStarWithPercent(Trim$(txtDocNo.Text), sLikeDocNo))
If MskMachine.Text <> sMskFormat Then sMachineNo = Trim$(Format_Machine(MskMachine.Text, False))
If mskDate(0).Text <> gConstMskDate Then sDocDateFrom = DateDMY2YMD(mskDate(0))
If mskDate(1).Text <> gConstMskDate Then sDocDateTo = DateDMY2YMD(mskDate(1))

If CboStatus.listindex = 0 Then
   sDOC_STATUS = gConstREPAIR_DOC_STATUS_OTHER_ORG
ElseIf CboStatus.listindex = 1 Then
   sDOC_STATUS = gConstREPAIR_DOC_STATUS_CLOSE
Else
   sDOC_STATUS = ""
End If

pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "LIKE_DOC_NO", sLikeDocNo) Then GoTo BEFORE_EXIT
If sDOC_NO <> "" Then
   If Not SASDAddVar(gSASc, pSASD, "DOC_NO", sDOC_NO) Then GoTo BEFORE_EXIT
End If
If sMachineNo <> "" Then
   If Not SASDAddVar(gSASc, pSASD, "DOH_NO", sMachineNo) Then GoTo BEFORE_EXIT
End If

If sDocDateFrom <> "" And sDocDateTo <> "" Then
   If Not SASDAddVar(gSASc, pSASD, "START_DOC_DATE", sDocDateFrom) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "END_DOC_DATE", sDocDateTo) Then GoTo BEFORE_EXIT
End If

If sDOC_STATUS <> "" Then
   If Not SASDAddVar(gSASc, pSASD, "DOC_STATUS", sDOC_STATUS) Then GoTo BEFORE_EXIT
End If

mServiceName = "E4_SrhRepairPerm"
If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then
   GoTo BEFORE_EXIT
End If

If Not SASDShow_Return_Get(gSASc, rcode) Then
   GoTo BEFORE_EXIT
End If

out_DOC_NO = SASDGetValue(gSASc, rcode, "DOC_NO")
out_doc_date = SASDGetValue(gSASc, rcode, "DOC_DATE")
out_doh_no = SASDGetValue(gSASc, rcode, "DOH_NO")
out_DOH_NAME = SASDGetValue(gSASc, rcode, "DOH_NAME")
out_CREATE_ORG_CODE_SCODE = SASDGetValue(gSASc, rcode, "CREATE_ORG_CODE_SCODE")
out_APPROVE_NAME = SASDGetValue(gSASc, rcode, "APPROVE_NAME")
out_CREATE_USER = SASDGetValue(gSASc, rcode, "CREATE_USER")
out_CREATE_DATETIME = SASDGetValue(gSASc, rcode, "CREATE_DATETIME")
out_UPDATE_USER = SASDGetValue(gSASc, rcode, "UPDATE_USER")
out_UPDATE_DATETIME = SASDGetValue(gSASc, rcode, "UPDATE_DATETIME")
out_REPAIR_PERM_ID = SASDGetValue(gSASc, rcode, "REPAIR_PERM_ID")
out_CREATE_ORG_ID = SASDGetValue(gSASc, rcode, "CREATE_ORG_ID")
out_DOH_ID = SASDGetValue(gSASc, rcode, "DOH_ID")

sData = gSASc.SASDGetValue(rcode, ROW_COUNT)
RowCount = val(sData)
ReDim pData(CONST_COL_COUNT - 1) As String

lng_DOC_NO = 1: lng_doc_date = 1
lng_doh_no = 1: lng_DOH_NAME = 1
lng_APPROVE_NAME = 1: lng_CREATE_ORG_CODE_SCODE = 1
lng_CREATE_USER = 1: lng_CREATE_DATETIME = 1
lng_UPDATE_USER = 1: lng_UPDATE_DATETIME = 1
lng_REPAIR_PERM_ID = 1: lng_CREATE_ORG_ID = 1
lng_DOH_ID = 1

For i = 0 To RowCount - 1
 
   pData(CONST_DOC_NO) = GetParam(out_DOC_NO, lng_DOC_NO, blnEOF)
   pData(CONST_DOC_DATE) = GetParam(out_doc_date, lng_doc_date, blnEOF)
   pData(CONST_DOH_NO) = GetParam(out_doh_no, lng_doh_no, blnEOF)
   pData(CONST_DOH_NAME) = GetParam(out_DOH_NAME, lng_DOH_NAME, blnEOF)
   pData(CONST_CREATE_ORG_CODE_SCODE) = GetParam(out_CREATE_ORG_CODE_SCODE, lng_CREATE_ORG_CODE_SCODE, blnEOF)
   pData(CONST_APPROVE_NAME) = GetParam(out_APPROVE_NAME, lng_APPROVE_NAME, blnEOF)
   pData(CONST_CREATE_USER) = GetParam(out_CREATE_USER, lng_CREATE_USER, blnEOF)
   pData(CONST_CREATE_DATETIME) = GetParam(out_CREATE_DATETIME, lng_CREATE_DATETIME, blnEOF)
   pData(CONST_UPDATE_USER) = GetParam(out_UPDATE_USER, lng_UPDATE_USER, blnEOF)
   pData(CONST_UPDATE_DATETIME) = GetParam(out_UPDATE_DATETIME, lng_UPDATE_DATETIME, blnEOF)
   pData(CONST_REPAIR_PERM_ID) = GetParam(out_REPAIR_PERM_ID, lng_REPAIR_PERM_ID, blnEOF)
   pData(CONST_DOH_ID) = GetParam(out_DOH_ID, lng_DOH_ID, blnEOF)
   pData(CONST_CREATE_ORG_ID) = GetParam(out_CREATE_ORG_ID, lng_CREATE_ORG_ID, blnEOF)
   
   pData(CONST_DOC_DATE) = ThaiDate(pData(CONST_DOC_DATE), True)
   pData(CONST_DOH_NO) = Format_Machine(pData(CONST_DOH_NO), True)
   pData(CONST_CREATE_ORG_CODE_SCODE) = Format_OrgAddress(pData(CONST_CREATE_ORG_CODE_SCODE), True)
   pData(CONST_CREATE_DATETIME) = ThaiDate(pData(CONST_CREATE_DATETIME))
   pData(CONST_UPDATE_DATETIME) = ThaiDate(pData(CONST_UPDATE_DATETIME))
   
   mCArray.Add pData
  
Next

mCGridEx.Rebind

LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub cmdFind_Click()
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
   Call gErrhandler.LogError(MODULE_NAME, "cmdFind_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ShowPopUpMachine()
On Error GoTo ErrHandle
   Dim sMachine As String
   
   frmEMSS_301.gCase = gConstCaseE5
   frmEMSS_301.show vbModal
   
   If frmEMSS_301.gConfirm Then
               
      sMachine = frmEMSS_301.gDOH_NO
      MskMachine.Text = sMachine
      Unload frmEMSS_301
      mLock.UnlockUI
      If MskMachine.enabled Then MskMachine.SetFocus
   End If
   

BEFORE_EXIT:
   Unload frmEMSS_301
   Exit Sub
ErrHandle:
   Unload frmEMSS_301
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpMachine")
   err.Raise gErrhandler.LastErrNo, "SelectDOH", gErrhandler.LastErrMsg
End Sub

Private Sub cmdOk_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If mCArray.ItemCount > 0 Then
      If Not FillData Then GoTo BEFORE_EXIT
      mblnCmdOK = True
      Unload Me
   End If
   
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

Private Function FillData() As Boolean
On Error GoTo ErrHandle
Dim iRow As Long
FillData = False

iRow = grdEX.RowIndex(grdEX.row)

s_DOC_NO = Trim$(mCArray.Data(iRow, CONST_DOC_NO))
s_REPAIR_PERM_ID = Trim$(mCArray.Data(iRow, CONST_REPAIR_PERM_ID))
s_ORG_ID = Trim$(mCArray.Data(iRow, CONST_CREATE_ORG_ID))

FillData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData")
   err.Raise gErrhandler.LastErrNo, "FillData", gErrhandler.LastErrMsg
End Function


Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim Errcode As Long
If Not ValidateData Then GoTo BEFORE_EXIT
If Not LoadData(Errcode) Then GoTo BEFORE_EXIT
If grdEX.enabled Then
   mLock.UnlockUI
   If grdEX.ItemCount > 0 Then
      grdEX.SetFocus
      grdEX.row = 1
      cmdOK.enabled = True
   Else
      cmdOK.enabled = False
      If txtDocNo.enabled Then txtDocNo.SetFocus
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

   Me.Caption = TITLE_NAME & space(1) & "[" & SCREEN_ID & "]"
   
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
Call InitGrid
Call SET_UI

Call ClearTextBox
cmdOK.enabled = False
mblnCmdOK = False
   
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

Private Sub LoadCombo()
On Error GoTo ErrHandle

CboStatus.Clear
CboStatus.AddItem "อนุมัติให้ซ่อม"
CboStatus.AddItem "ปิดการอนุมัติ"
CboStatus.AddItem ""
CboStatus.listindex = 2

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadCombo")
   err.Raise gErrhandler.LastErrNo, "LoadCombo", gErrhandler.LastErrMsg
End Sub

Private Sub SET_UI()
On Error GoTo ErrHandle

Call CenterForm(Me)
If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
   MskMachine.Mask = gConstMachineMask9
Else ' นอกเงินทุน
   MskMachine.Mask = gConstMachineMask8
End If
Call LoadCombo

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SET_UI")
   err.Raise gErrhandler.LastErrNo, "SET_UI", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid()
On Error GoTo ErrHandle

Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Call Grid_Init_Default(grdEX, False, True, True)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่บันทึก", 2, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำ", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 3, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อเครื่องจักรกล", 5, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกล", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้อนุมัติ", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้สร้าง", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่สร้าง", 4, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้แก้ไข", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่แก้ไข", 4, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "REPAIR_PERM_ID", 0, jgexAlignLeft, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ORG_ID", 0, jgexAlignCenter, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "DOH_ID", 0, jgexAlignLeft, , , False)

m_TotalWidth = 15

   
Call CrateGrid(grdEX, m_GXColumns, m_TotalWidth)

Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray
Call mCArray.init(CONST_COL_COUNT)
Call mCGridEx.InitObject(grdEX, mCArray, , False)

mCGridEx.AutoSortColumn = False
mCGridEx.NotColumnResize = True

  

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ClearTextBox()
On Error GoTo ErrHandle
Dim obj As control
            
   For Each obj In Controls
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      ElseIf TypeOf obj Is MaskEdBox Then
         If obj.name = MskMachine.name Then
            If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
               obj.Text = gConstMachineFormat9
            Else ' นอกเงินทุน
               obj.Text = gConstMachineFormat8
            End If
            obj.tag = ""
         Else  ' Date
            obj.Text = gConstMskDate
         End If
      ElseIf TypeOf obj Is ComboBox Then
         obj.listindex = 2
      End If
   Next

Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearTextBox")
   err.Raise gErrhandler.LastErrNo, "ClearTextBox", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
If Not mCArray Is Nothing Then Set mCArray = Nothing
If Not mCGridEx Is Nothing Then Set mCGridEx = Nothing
If Not mLock Is Nothing Then Set mLock = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Sub grdEX_DblClick()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
mLock.UnlockUI
Call cmdOk_Click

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

Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle

   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_GotFocus(Index As Integer)
On Error GoTo ErrHandle

Call SetHighLightMaskEdBox(mskDate(Index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskMachine_Change()
On Error GoTo ErrHandle

   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskMachine_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskMachine_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightMaskEdBox(MskMachine)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskMachine_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo_Change()
On Error GoTo ErrHandle

   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtDocNo)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
