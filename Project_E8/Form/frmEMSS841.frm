VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS841 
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
      TabIndex        =   7
      Top             =   120
      Width           =   8235
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   6720
         TabIndex        =   2
         Top             =   240
         Width           =   1335
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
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
      Begin EMS.SmartTextBox txtYear 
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
   Begin VB.CommandButton cmdOk 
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
      ColumnsCount    =   3
      Column(1)       =   "frmEMSS841.frx":0000
      Column(2)       =   "frmEMSS841.frx":0148
      Column(3)       =   "frmEMSS841.frx":0274
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS841.frx":03A8
      FormatStyle(2)  =   "frmEMSS841.frx":0504
      FormatStyle(3)  =   "frmEMSS841.frx":05B4
      FormatStyle(4)  =   "frmEMSS841.frx":0668
      FormatStyle(5)  =   "frmEMSS841.frx":0740
      FormatStyle(6)  =   "frmEMSS841.frx":07F8
      ImageCount      =   0
      PrinterProperties=   "frmEMSS841.frx":08D8
   End
End
Attribute VB_Name = "frmEMSS841"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS841"
Private Const TITLE_NAME = "ค้นหาเลขที่ประกาศ"
Private Const SCREEN_ID = "EMSS841"

Private mLike_Doc_No As String
Private mDoc_No As String
Private mDisPosalMethodID As String
Private mCArray As CgrdArray
Private mCGridEx As CGridEX
'
Private mCase As String  '  เฉพาะ case ที่เป็น พัสดุ

Private Const CONST_COL_COUNT = 11
Private Const CONST_BUDGET_YEAR = 0
Private Const CONST_DOC_NO = 1
Private Const CONST_DOC_DATE = 2
Private Const CONST_DISPLAY_STATUS = 3
Private Const CONST_CREATE_USER = 4
Private Const CONST_CREATE_DATETIME = 5
Private Const CONST_UPDATE_USER = 6
Private Const CONST_UPDATE_DATETIME = 7
Private Const CONST_DISPOSAL_ID = 8
Private Const CONST_DOC_STATUS = 9
Private Const CONST_P126DOC_STATUS = 10
Private mServiceName As String
Private mblnCmdOK As Boolean

Private s_BUDGET_YEAR As String
Private s_DOC_NO As String
Private s_DOC_STATUS As String
Private s_DOC_DATE As String
Private s_DISPOSAL_ID As String
Private s_CREATE_USER As String
Private s_CREATE_DATETIME As String
Private s_UPDATE_USER As String
Private s_UPDATE_DATETIME As String
Private mOtherDis As Boolean
Private mEMS842 As Boolean

Public Property Let gOtherDis(pData As Boolean)
      mOtherDis = pData
End Property

Public Property Let gEMS842(pData As Boolean)
   mEMS842 = pData
End Property

Public Property Let gCase(pData As String)
   mCase = pData
End Property

Public Property Let gDISPOSAL_METHOD_ID(pData As String)
   mDisPosalMethodID = pData
End Property

Public Property Get gUPDATE_DATETIME() As String
   gUPDATE_DATETIME = s_UPDATE_DATETIME
End Property

Public Property Get gUPDATE_USER() As String
   gUPDATE_USER = s_UPDATE_USER
End Property

Public Property Get gCREATE_DATETIME() As String
   gCREATE_DATETIME = s_CREATE_DATETIME
End Property

Public Property Get gCREATE_USER() As String
   gCREATE_USER = s_CREATE_USER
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

Public Property Get gDISPOSAL_ID() As String
   gDISPOSAL_ID = s_DISPOSAL_ID
End Property

Public Property Get gConfirm() As Boolean
   gConfirm = mblnCmdOK
End Property

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call ClearTextBox
mCArray.Clear
mCGridEx.DataClear
mCGridEx.Rebind
cmdOk.enabled = False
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
mblnCmdOK = False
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

If Trim$(txtYear.Text) = "" And Trim$(txtDocNo.Text) = "" Then
   Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   txtYear.SetFocus
   GoTo BEFORE_EXIT
End If

'If Trim$(txtYear.Text) <> "" Then
'   If Not IsNumeric(txtYear.Text) Or Len(txtYear.Text) <> 4 Or val(txtYear.Text) < 2500 Then
'        Call GetResMsg(0, GetMsg(Invalid_Data, "ประจำปีงบประมาณ", " [YYYY]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'        mLock.UnlockUI
'        txtYear.SetFocus
'        GoTo BEFORE_EXIT
'   End If
'End If
If Not Validate_Year(txtYear, False) Then
   mLock.UnlockUI
   txtYear.SetFocus
   GoTo BEFORE_EXIT
End If

If Trim(txtDocNo.Text) <> "" Then
   mDoc_No = ReplaceStarWithPercent(txtDocNo.Text, mLike_Doc_No)
Else
   mLike_Doc_No = "N"
End If

ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function LoadData_Part(ByRef errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long, ColCount As Long
Dim sData As String, sColCount As String
Dim pData() As String
Dim pDataReturn() As String
Dim i As Long
Dim sYear As String
LoadData_Part = False
mCArray.Clear
sYear = Trim$(txtYear.Text)

pSASD = gSaSc.SASDAlloc
If Not modUtil.SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "DISPOSAL_METHOD_ID", mDisPosalMethodID) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "LIKE_DOC_NO", mLike_Doc_No) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
If sYear <> "" Then
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sYear) Then GoTo BEFORE_EXIT
End If
If Trim$(txtDocNo.Text) <> "" Then
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "DOC_NO", mDoc_No) Then GoTo BEFORE_EXIT
End If
'mServiceName = "E8_SrhPartBefDisposal"
mServiceName = "E8_SrhPartDisposalAct"
If Not CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
If rcode <= 0 Then
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, RET_CODE)
If val(sData) = RET_DATA_NOT_FOUND Then
   mCGridEx.Rebind
   LoadData_Part = True
   Call GetResMsg(0, GetMsg(No_Data_Found), , vbInformation, MSG_TITLE_INFORMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, RET_MSG)
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, ROW_COUNT)
Rowcount = val(sData)
sColCount = gSaSc.SASDGetValue(rcode, COL_COUNT)
ColCount = val(sColCount)
ReDim pDataReturn(ColCount - 1) As String
ReDim pData(CONST_COL_COUNT - 1) As String

For i = 0 To Rowcount - 1
   Call GetData_Record_Array(gSaSc, rcode, pDataReturn, i)
   pData(CONST_BUDGET_YEAR) = pDataReturn(0)
   pData(CONST_DOC_NO) = pDataReturn(1)
   pData(CONST_DOC_DATE) = pDataReturn(2)
   pData(CONST_CREATE_USER) = pDataReturn(3)
   pData(CONST_CREATE_DATETIME) = pDataReturn(4)
   pData(CONST_UPDATE_USER) = pDataReturn(5)
   pData(CONST_UPDATE_DATETIME) = pDataReturn(6)
   pData(CONST_DISPOSAL_ID) = pDataReturn(7)
   pData(CONST_DOC_STATUS) = pDataReturn(8)
   
   pData(CONST_UPDATE_DATETIME) = ThaiDate(pData(CONST_UPDATE_DATETIME))
   pData(CONST_CREATE_DATETIME) = ThaiDate(pData(CONST_CREATE_DATETIME))

      If CONST_DOC_STATUS_CLOSE_CODE = pData(CONST_DOC_STATUS) Then
         pData(CONST_DISPLAY_STATUS) = CONST_DOC_STATUS_CLOSE_NAME
      End If
      
      If CONST_DOC_STATUS_OPEN_CODE = pData(CONST_DOC_STATUS) Then
         pData(CONST_DISPLAY_STATUS) = CONST_DOC_STATUS_OPEN_NAME
      End If
      
      If CONST_DOC_STATUS_WITHDRAW_CODE = pData(CONST_DOC_STATUS) Then
         pData(CONST_DISPLAY_STATUS) = CONST_DOC_STATUS_WITHDRAW_NAME
      End If
      
      'เพิ่ม 21/3/2562
      If "D" = pData(CONST_DOC_STATUS) Then
         pData(CONST_DISPLAY_STATUS) = "จบการประมูล (ผู้ซื้อไม่มารับของ)"
      End If

   pData(CONST_DOC_DATE) = ThaiDate(pData(CONST_DOC_DATE), True)
   mCArray.Add pData
Next

mCGridEx.Rebind
LoadData_Part = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData_Part")
   Err.Raise gErrhandler.LastErrNo, "LoadData_Part", gErrhandler.LastErrMsg
End Function



Private Function LoadData(ByRef errcode As Long) As Boolean
   On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim sData As String
   Dim pData() As String
   Dim i As Long
   Dim sYear As String
   LoadData = False
   mCArray.Clear
   sYear = Trim$(txtYear.Text)
   pSASD = gSaSc.SASDAlloc
   If Not modUtil.SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "DISPOSAL_METHOD_ID", mDisPosalMethodID) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "LIKE_DOC_NO", mLike_Doc_No) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If sYear <> "" Then
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sYear) Then GoTo BEFORE_EXIT
   End If
   If Trim$(txtDocNo.Text) <> "" Then
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "DOC_NO", mDoc_No) Then GoTo BEFORE_EXIT
   End If
   If mEMS842 Then
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "SHOW_P126_STATUS", "Y") Then GoTo BEFORE_EXIT
   Else
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "SHOW_P126_STATUS", "N") Then GoTo BEFORE_EXIT
   End If
   
   mServiceName = "E8_SrhEQDisposal"
   If Not CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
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
   
   For i = 0 To Rowcount - 1
      ReDim pData(CONST_COL_COUNT - 1) As String
      pData(CONST_BUDGET_YEAR) = SASDGetValue_Array(gSaSc, rcode, "BUDGET_YEAR", i)
      pData(CONST_DOC_NO) = SASDGetValue_Array(gSaSc, rcode, "DOC_NO", i)
      pData(CONST_DOC_DATE) = SASDGetValue_Array(gSaSc, rcode, "DOC_DATE", i)
      pData(CONST_DOC_STATUS) = Trim(SASDGetValue_Array(gSaSc, rcode, "DOC_STATUS", i))
      pData(CONST_DISPLAY_STATUS) = SASDGetValue_Array(gSaSc, rcode, "STATUS", i)
      pData(CONST_P126DOC_STATUS) = Trim(SASDGetValue_Array(gSaSc, rcode, "P126DOC_STATUS", i))
      pData(CONST_CREATE_USER) = SASDGetValue_Array(gSaSc, rcode, "CREATE_USER", i)
      pData(CONST_CREATE_DATETIME) = SASDGetValue_Array(gSaSc, rcode, "CREATE_DATETIME", i)
      pData(CONST_UPDATE_USER) = SASDGetValue_Array(gSaSc, rcode, "UPDATE_USER", i)
      pData(CONST_UPDATE_DATETIME) = SASDGetValue_Array(gSaSc, rcode, "UPDATE_DATETIME", i)
      pData(CONST_DISPOSAL_ID) = SASDGetValue_Array(gSaSc, rcode, "DISPOSAL_ID", i)
      pData(CONST_DISPOSAL_ID) = SASDGetValue_Array(gSaSc, rcode, "DISPOSAL_ID", i)
      pData(CONST_UPDATE_DATETIME) = ThaiDate(pData(CONST_UPDATE_DATETIME))
      pData(CONST_CREATE_DATETIME) = ThaiDate(pData(CONST_CREATE_DATETIME))
      pData(CONST_DOC_DATE) = ThaiDate(pData(CONST_DOC_DATE), True)
      
'      If CONST_DOC_STATUS_CLOSE_CODE = pData(CONST_DOC_STATUS) Then
'         pData(CONST_DISPLAY_STATUS) = CONST_DOC_STATUS_CLOSE_NAME
'      End If
'
'      If CONST_DOC_STATUS_OPEN_CODE = pData(CONST_DOC_STATUS) Then
'         pData(CONST_DISPLAY_STATUS) = CONST_DOC_STATUS_OPEN_NAME
'      End If
'
'      If CONST_DOC_STATUS_WITHDRAW_CODE = pData(CONST_DOC_STATUS) Then
'         pData(CONST_DISPLAY_STATUS) = CONST_DOC_STATUS_WITHDRAW_NAME
'      End If
      
      
      If mEMS842 Then
         If "Y" = pData(CONST_P126DOC_STATUS) Then
            pData(CONST_DISPLAY_STATUS) = "ปรับปรุงทะเบียน"
         Else
            pData(CONST_DISPLAY_STATUS) = "ยังไม่ปรับปรุงทะเบียน"
         End If
      End If
   
      mCArray.Add pData
   Next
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
   If mCArray.ItemCount > 0 Then
      Call FillData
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

Private Sub FillData()
   On Error GoTo ErrHandle
   Dim iRow As Long
   iRow = grdEX.RowIndex(grdEX.Row)
   s_BUDGET_YEAR = Trim$(mCArray.data(iRow, CONST_BUDGET_YEAR))
   s_DOC_NO = Trim$(mCArray.data(iRow, CONST_DOC_NO))
   s_DOC_DATE = Trim$(mCArray.data(iRow, CONST_DOC_DATE))
   s_DISPOSAL_ID = Trim$(mCArray.data(iRow, CONST_DISPOSAL_ID))
   s_CREATE_USER = Trim$(mCArray.data(iRow, CONST_CREATE_USER))
   s_CREATE_DATETIME = Trim$(mCArray.data(iRow, CONST_CREATE_DATETIME))
   s_UPDATE_USER = Trim$(mCArray.data(iRow, CONST_UPDATE_USER))
   s_UPDATE_DATETIME = Trim$(mCArray.data(iRow, CONST_UPDATE_DATETIME))
   s_DOC_STATUS = Trim$(mCArray.data(iRow, CONST_DOC_STATUS))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData")
   Err.Raise gErrhandler.LastErrNo, "FillData", gErrhandler.LastErrMsg
End Sub

Private Sub cmdSearch_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim errcode As Long
   If Not ValidateData Then GoTo BEFORE_EXIT
   If mCase = gConstCasePART Then ' case ขายทอดตลาดพัสดุ
      If Not LoadData_Part(errcode) Then Call CHECK_ENABLED_UI(Me, False, cmdExit.name): GoTo BEFORE_EXIT
   Else  ' case ขายทอดตลาดเครื่องจักรกล
      If Not LoadData(errcode) Then Call CHECK_ENABLED_UI(Me, False, cmdExit.name): GoTo BEFORE_EXIT
   End If
   If grdEX.enabled Then
      mLock.UnlockUI
      If grdEX.ItemCount > 0 Then
         grdEX.SetFocus
         grdEX.Row = 1
         cmdOk.enabled = True
      Else
         cmdOk.enabled = False
         If Trim$(txtYear.Text) <> "" Then
            txtYear.SetFocus
         ElseIf Trim$(txtDocNo.Text) <> "" Then
            txtDocNo.SetFocus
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
   If mOtherDis Then
      Me.Caption = "ค้นหาเลขที่บันทึก" & Space(1) & "[" & SCREEN_ID & "]"
      Label2.Caption = "เลขที่บันทึก"
   End If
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
   Call InitGrid
   Call ClearTextBox
   cmdOk.enabled = False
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

Private Sub SET_UI()
   On Error GoTo ErrHandle
   Call CenterForm(Me)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SET_UI")
   Err.Raise gErrhandler.LastErrNo, "SET_UI", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid()
   On Error GoTo ErrHandle
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   Call Grid_Init_Default(grdEX, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบประมาณ", 3, jgexAlignCenter)
   If mOtherDis Then
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่บันทึก", 4, jgexAlignLeft)
   Else
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ประกาศ", 4, jgexAlignLeft)
   End If
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้สร้าง", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่สร้าง", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้แก้ไข", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่แก้ไข", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "DISPOSAL_ID", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "P126", 0, jgexAlignLeft, , , False)
   m_TotalWidth = 18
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
   If Not mCArray Is Nothing Then Set mCArray = Nothing
   If Not mCGridEx Is Nothing Then Set mCGridEx = Nothing
   If Not mLock Is Nothing Then Set mLock = Nothing
   If Not frmEMSS841 Is Nothing Then Set frmEMSS841 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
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

Private Sub txtDocNo_Change()
   On Error GoTo ErrHandle
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEx.DataClear
      mCGridEx.Rebind
      cmdOk.enabled = False
   End If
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
   Err.Raise gErrhandler.LastErrNo, "txtDocNo_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtYear_Change()
   On Error GoTo ErrHandle
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEx.DataClear
      mCGridEx.Rebind
      cmdOk.enabled = False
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

