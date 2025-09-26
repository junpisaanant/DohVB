VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS176 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7020
   ClientLeft      =   -690
   ClientTop       =   1320
   ClientWidth     =   15240
   LinkTopic       =   "Form1"
   ScaleHeight     =   7020
   ScaleWidth      =   15240
   ShowInTaskbar   =   0   'False
   Begin VB.Frame fraButtom 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "Frame4"
      Height          =   420
      Left            =   45
      TabIndex        =   12
      Top             =   6570
      Width           =   11535
      Begin VB.CommandButton cmdExit 
         Caption         =   "ออก"
         Height          =   375
         Left            =   10170
         TabIndex        =   10
         Top             =   0
         Width           =   1335
      End
      Begin VB.CommandButton cmdAdd 
         Caption         =   "เพิ่ม"
         Height          =   375
         Left            =   0
         TabIndex        =   6
         Top             =   0
         Width           =   1335
      End
      Begin VB.CommandButton cmdEdit 
         Caption         =   "แก้ไข"
         Height          =   375
         Left            =   1395
         TabIndex        =   7
         Top             =   0
         Width           =   1335
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "ลบ"
         Height          =   375
         Left            =   2790
         TabIndex        =   8
         Top             =   0
         Width           =   1335
      End
      Begin VB.CommandButton cmdSave 
         Caption         =   "บันทึก"
         Height          =   375
         Left            =   8640
         TabIndex        =   9
         Top             =   0
         Width           =   1335
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ยกเลิก"
         Height          =   375
         Left            =   10170
         TabIndex        =   0
         Top             =   0
         Width           =   1335
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6540
      Left            =   45
      TabIndex        =   11
      Top             =   0
      Width           =   11550
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   960
         Left            =   90
         TabIndex        =   13
         Top             =   5490
         Width           =   11355
         Begin VB.CommandButton cmdCalen1 
            Enabled         =   0   'False
            Height          =   315
            Index           =   1
            Left            =   7860
            Picture         =   "frmEMSS176.frx":0000
            Style           =   1  'Graphical
            TabIndex        =   5
            TabStop         =   0   'False
            Top             =   570
            Width           =   375
         End
         Begin VB.CommandButton cmdCalen1 
            Enabled         =   0   'False
            Height          =   315
            Index           =   0
            Left            =   5640
            Picture         =   "frmEMSS176.frx":0700
            Style           =   1  'Graphical
            TabIndex        =   3
            TabStop         =   0   'False
            Top             =   570
            Width           =   375
         End
         Begin EMS.SmartTextBox txtBudgetYear 
            Height          =   315
            Left            =   4410
            TabIndex        =   1
            Top             =   210
            Width           =   795
            _ExtentX        =   1402
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   0
            MaxLength       =   4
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
            Left            =   4410
            TabIndex        =   2
            Top             =   585
            Width           =   1185
            _ExtentX        =   2090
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
            Left            =   6615
            TabIndex        =   4
            Top             =   585
            Width           =   1185
            _ExtentX        =   2090
            _ExtentY        =   503
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin VB.Label lblReqToDate 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง "
            ForeColor       =   &H00FF0000&
            Height          =   330
            Left            =   4710
            TabIndex        =   16
            Top             =   600
            Width           =   1860
         End
         Begin VB.Label lblReqFromDate 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "จากวันที่ "
            ForeColor       =   &H00FF0000&
            Height          =   330
            Left            =   2505
            TabIndex        =   15
            Top             =   600
            Width           =   1860
         End
         Begin VB.Label lblBudgetYear 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ประจำปีงบประมาณ "
            ForeColor       =   &H00FF0000&
            Height          =   330
            Left            =   1920
            TabIndex        =   14
            Top             =   220
            Width           =   2445
         End
      End
      Begin GridEX20.GridEX grdEX 
         Height          =   5235
         Left            =   90
         TabIndex        =   17
         Top             =   225
         Width           =   11355
         _ExtentX        =   20029
         _ExtentY        =   9234
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         HeaderStyle     =   3
         MethodHoldFields=   -1  'True
         AllowEdit       =   0   'False
         BorderStyle     =   3
         GroupByBoxVisible=   0   'False
         RowHeaders      =   -1  'True
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmEMSS176.frx":0E00
         FormatStyle(2)  =   "frmEMSS176.frx":0F5C
         FormatStyle(3)  =   "frmEMSS176.frx":100C
         FormatStyle(4)  =   "frmEMSS176.frx":10C0
         FormatStyle(5)  =   "frmEMSS176.frx":1198
         FormatStyle(6)  =   "frmEMSS176.frx":1250
         ImageCount      =   0
         PrinterProperties=   "frmEMSS176.frx":1330
      End
   End
End
Attribute VB_Name = "frmEMSS176"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'frame.width = 11550
Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS176"
Private Const SCREEN_ID = "EMSS176"
Private Const TITLE_NAME = "กำหนดช่วงเวลาบันทึกความต้องการ"

Private errCode As Long

Private mCArray As CgrdArray
Private mCGridEX As CGridEX

Private mReqPeriodID As String

Private Const CONST_COL_COUNT = 9
Private Const CONST_SEQ_NUMBER = 0
Private Const CONST_BUDGET_YEAR = 1
Private Const CONST_REQ_FROM_DATE = 2
Private Const CONST_REQ_TO_DATE = 3
Private Const CONST_CREATE_USER = 4
Private Const CONST_CREATE_DATETIME = 5
Private Const CONST_UPDATE_USER = 6
Private Const CONST_UPDATE_DATETIME = 7
Private Const CONST_REQ_PERIOD_ID = 8


Private Type TypeMode
   Mode As Enum_ScrMode
End Type
Private mScreenMode As TypeMode


Private mRowAmount As Long
Private mServiceName As String
Private mOBJECT_CODE As String

Public Property Let gOBJECT_CODE(pData As String)
      mOBJECT_CODE = pData
End Property

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   mScreenMode.Mode = Add
   Call SetMode(Me, mScreenMode.Mode)
   GrdEX.enabled = False
   Call manageObject(mScreenMode.Mode)
   Call manageButton(mScreenMode.Mode)
   Call ClearField
   
   mLock.UnlockUI
   txtBudgetYear.SetFocus
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub cmdCalen1_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call ClickCalendar(mskDate(Index))
If Not mLock Is Nothing Then mLock.UnlockUI
If mskDate(Index).enabled Then mskDate(Index).SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCalen1_Click")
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

   'Call bSetUI(Initial)
   If GrdEX.ItemCount > 0 Then
      mScreenMode.Mode = Ready
      Call FillData
   Else
      mScreenMode.Mode = Initial
      Call ClearField
   End If
   
   Call manageObject(mScreenMode.Mode)
   Call manageButton(mScreenMode.Mode)
   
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

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call MycmdDelete_Click

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDelete_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub MycmdDelete_Click()
On Error GoTo ErrHandle
Dim sDetail As String
   
   sDetail = Replace(TITLE_NAME, "ข้อมูล", "")
   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   Screen.MousePointer = vbHourglass
   
   If Not DeleteData Then GoTo BEFORE_EXIT
   
   If GrdEX.ItemCount > 0 Then
      mScreenMode.Mode = Ready
   Else
      mScreenMode.Mode = Initial
   End If
   
   Call manageObject(mScreenMode.Mode)
   Call manageButton(mScreenMode.Mode)
   
   Call SetMode(Me, mScreenMode.Mode)
   Call ClearField
   
   Call LoadData
   Call FillData
   
   Screen.MousePointer = vbDefault

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MycmdDelete_Click")
   Err.Raise gErrhandler.LastErrNo, "MycmdDelete_Click", gErrhandler.LastErrMsg
End Sub


Private Sub ListOrderSeq()
'On Error GoTo ErrHandle
'Dim i As Long

'For i = 1 To mCArray.ItemCount
'   mCArray.data(i, CONST_NO) = i
'Next
'
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "ListOrderSeq")
'   Err.Raise gErrhandler.LastErrNo, "ListOrderSeq", gErrhandler.LastErrMsg
End Sub

Private Function Delete_ToDB() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sYear As String
Dim sData As String

Delete_ToDB = False
sYear = Trim$(mCArray.data(GrdEX.RowIndex(GrdEX.row), CONST_BUDGET_YEAR))

pSASD = gSaSc.SASDAlloc
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sYear) Then GoTo BEFORE_EXIT
If Not AddEXtra_Var(gSaSc, pSASD) Then GoTo BEFORE_EXIT

mServiceName = "E9_DelSetPeriod"
rcode = gSaSc.CallService(mServiceName, pSASD, CALL_SERVICE_TIMEOUT_TRANSECTION)

If rcode <= 0 Then
   Call GetResMsg(ERR_CODE_DELETE_FAIL, , mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_INVALID_PRECONDITION Or val(sData) = RET_DUPLICATE_DATA Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG_TH")
   Call GetResMsg(0, GetMsg(Delete_Data_Fail, sData), , vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_DELETE_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

Delete_ToDB = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Delete_ToDB")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function



Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   mScreenMode.Mode = edit
   Call SetMode(Me, mScreenMode.Mode)
   Call manageObject(mScreenMode.Mode)
   Call manageButton(mScreenMode.Mode)
   mLock.UnlockUI
   txtBudgetYear.Locked = True
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

    Unload Me
    
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim tmpYear As String
   If Trim(txtBudgetYear.Text) <> "" Then tmpYear = txtBudgetYear.Text
   If Not Validate_Data Then GoTo BEFORE_EXIT
   
   If mScreenMode.Mode = Add Then
      If Not InsertData Then GoTo BEFORE_EXIT
      mScreenMode.Mode = Ready

      Call SetMode(Me, mScreenMode.Mode)
      Call ClearField
   Else
      If Not UpdateData Then GoTo BEFORE_EXIT
      mScreenMode.Mode = Ready
      Call SetMode(Me, mScreenMode.Mode)
   End If
   
   Call LoadData
   
   Call manageObject(mScreenMode.Mode)
   Call manageButton(mScreenMode.Mode)
   If tmpYear <> "" Then
      GrdEX.row = mCArray.FindPattern(CONST_BUDGET_YEAR, tmpYear)
   End If
   
   Call FillData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSave_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Function Validate_Data() As Boolean
On Error GoTo ErrHandle
   Dim pRetDate As Date

   Validate_Data = False
   
   If Trim$(txtBudgetYear.Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblBudgetYear.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI: If txtBudgetYear.enabled Then txtBudgetYear.SetFocus
         GoTo BEFORE_EXIT
   End If
   
   If mskDate(0) = gConstMskDate Or mskDate(0) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblReqFromDate.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(0).Text, True, pRetDate, lblReqFromDate.Caption, True, False) Then
      mLock.UnlockUI
      mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
      
   
   If mskDate(1) = gConstMskDate Or mskDate(1) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblReqToDate.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      mskDate(1).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   
   If Not Validate_Date(mskDate(1).Text, True, pRetDate, lblReqToDate.Caption, True, False) Then
      mLock.UnlockUI
      mskDate(1).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateDateFromTo(mskDate(0).Text, mskDate(1).Text, lblReqFromDate.Caption, lblReqToDate.Caption, False) Then
      mLock.UnlockUI
      mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If

   Validate_Data = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Data")
   Err.Raise gErrhandler.LastErrNo, "Validate_Data", gErrhandler.LastErrMsg
End Function


Private Function Input_InsVarData(ByVal pSASD As Long) As Boolean
On Error GoTo ErrHandle
   Dim sFLAG_CURRENT As String

   Input_InsVarData = False

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If mScreenMode.Mode = edit Then
      If Not SASDAddVar(gSaSc, pSASD, "REQ_PERIOD_ID", mReqPeriodID) Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", Trim$(txtBudgetYear.Text)) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSaSc, pSASD, "REQ_FROM_DATE", DateDMY2YMD(mskDate(0).Text)) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDAddVar(gSaSc, pSASD, "REQ_TO_DATE", DateDMY2YMD(mskDate(1).Text)) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUserName) Then
      GoTo BEFORE_EXIT
   End If
   
   Input_InsVarData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Input_InsVarData")
   Err.Raise gErrhandler.LastErrNo, "Input_InsVarData", gErrhandler.LastErrMsg
End Function

Private Function InsertData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String

InsertData = False

   pSASD = gSaSc.SASDAlloc

   'Input Data
   If Not Input_InsVarData(pSASD) Then GoTo BEFORE_EXIT

   'Call Service
   If Not CallService(gSaSc, "E1_InsReqPeriod", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT

   'Check Data Return
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   'Call Message Show Add Data Complete
   Call GetResMsg(0, GetMsg(Add_Data_Ready), , vbExclamation, MSG_TITLE_INFORMATION)

InsertData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "InsertData")
   Err.Raise gErrhandler.LastErrNo, "InsertData", gErrhandler.LastErrMsg
End Function


Private Function UpdateData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String

UpdateData = False

   pSASD = gSaSc.SASDAlloc

   'Input Data
   If Not Input_InsVarData(pSASD) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "E1_UpdReqPeriod", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT

   'Call Message Show Edit Data Complete
   Call GetResMsg(0, GetMsg(Edit_Data_Ready), , vbExclamation, MSG_TITLE_INFORMATION)

   UpdateData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateData")
   Err.Raise gErrhandler.LastErrNo, "UpdateData", gErrhandler.LastErrMsg
End Function


Private Function DeleteData() As Boolean
On Error GoTo ErrHandle
Dim sData As String
Dim pSASD As Long
Dim rcode As Long

DeleteData = False

   pSASD = gSaSc.SASDAlloc

   'Input Data
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "REQ_PERIOD_ID", mReqPeriodID) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "E1_DelReqPeriod", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Delete(gSaSc, rcode) Then GoTo BEFORE_EXIT

   'Call Message Show Add Data Complete
   Call GetResMsg(0, GetMsg(Delete_Data_Ready), , vbExclamation, MSG_TITLE_INFORMATION)

DeleteData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function


Private Sub Set_Focus_Grid(ByVal blnAdd As Boolean, ByVal sData As String)
On Error GoTo ErrHandle
Dim lngResult As Long

If blnAdd Then   ' Case   Add

   lngResult = mCArray.FindItem(CONST_BUDGET_YEAR, sData)
   If lngResult > 0 Then
      GrdEX.row = lngResult
   End If
   
Else     'Case Update
   lngResult = mCArray.FindItem(CONST_BUDGET_YEAR, sData)
   If lngResult > 0 Then
      GrdEX.row = lngResult
   End If
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Set_Focus_Grid")
   Err.Raise gErrhandler.LastErrNo, "Set_Focus_Grid", gErrhandler.LastErrMsg
End Sub


Private Function Check_PeriodFrom(pYear As Long, pDate As String) As Boolean
On Error GoTo ErrHandle

Dim temp As String
   Dim final As String
   Dim i As Long
   
   Check_PeriodFrom = True
   final = "30/09/"
   If Len(pYear) = 0 Then Exit Function
   temp = pYear - 1
   final = final & Right(temp, 4)

   i = DateCompare(pDate, final)
   If i > 0 Then
      Check_PeriodFrom = False
      GoTo BEFORE_EXIT:
   End If


BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Check_PeriodFrom")
   Err.Raise gErrhandler.LastErrNo, "Check_PeriodFrom", gErrhandler.LastErrMsg
End Function

Private Function Check_PeriodTo(pYear As Long, pDate As String) As Boolean
On Error GoTo ErrHandle

Dim temp As String
   Dim final As String
   Dim i As Long
   
   Check_PeriodTo = True
   final = "29/09/"
   If Len(pYear) = 0 Then Exit Function
   temp = pYear
   final = final & Right(temp, 4)

   i = DateCompare(pDate, final)
   If i < 0 Then
      Check_PeriodTo = False
      GoTo BEFORE_EXIT:
   End If


BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Check_PeriodFrom")
   Err.Raise gErrhandler.LastErrNo, "Check_PeriodTo", gErrhandler.LastErrMsg
End Function


Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

    frmMain.lblScreenName.Caption = TITLE_NAME
    frmMain.cStatusBar1.FormNo = SCREEN_ID
    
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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   If Not mCArray Is Nothing Then Set mCArray = Nothing
   If Not mCGridEX Is Nothing Then Set mCGridEX = Nothing
   If Not mLock Is Nothing Then Set mLock = Nothing
   Set frmEMSS176 = Nothing
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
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

   mScreenMode.Mode = Initial
   
   
   Me.tag = SCREEN_ID
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   
   Call initGrid
   Call InitForm_Style(Me, True, True, True)

   Call Chk_Enable_Cmd
      
   Call LoadData
   Call FillData
   
   If GrdEX.ItemCount > 0 Then
      mScreenMode.Mode = Ready
   End If
   
   Call manageObject(mScreenMode.Mode)
   Call manageButton(mScreenMode.Mode)
      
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

Private Sub Chk_Enable_Cmd()
On Error GoTo ErrHandle

cmdEdit.enabled = cBoolTag(cmdEdit.tag)
cmdDelete.enabled = cBoolTag(cmdDelete.tag)


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Chk_Enable_Cmd")
   Err.Raise gErrhandler.LastErrNo, "Chk_Enable_Cmd", gErrhandler.LastErrMsg
End Sub


Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim pCode As String
Dim pMsg As String
Dim cls As clsPipeData

Dim pTmp1 As String
Dim tmpRow As Long

   pTmp1 = ""
   LoadData = False
   
   If GrdEX.row > 0 Then tmpRow = GrdEX.row
   

   
   mCArray.Clear
   mCGridEX.Rebind
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSaSc, "E1_LstReqPeriod", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT
   
   pCode = gSaSc.SASDGetValue(rcode, "RET_CODE")
   pMsg = gSaSc.SASDGetValue(rcode, "RET_MSG")

   If pCode <> 0 Then
      If pCode = RET_DATA_NOT_FOUND Then
         'If bFromLoad = True Then GoTo BEFORE_EXIT
         gDetail = pMsg
         MsgBox GetMsg(No_Data_Found), vbExclamation, MSG_TITLE_EXCLAMATION
      Else
         gDetail = pMsg
         MsgBox GetMsg(Load_Data_Fail), vbExclamation
      End If
      GoTo BEFORE_EXIT
   End If

   sData = gSaSc.SASDGetValue(rcode, "ROW_COUNT")
   RowCount = val(sData)

   If RowCount < 1 Then GoTo BEFORE_EXIT

   ReDim pData(CONST_COL_COUNT - 1) As String

   Set cls = New clsPipeData
   If Not cls.init(gSaSc, ColumnPipe, RowCount, CONST_COL_COUNT, rcode) Then GoTo BEFORE_EXIT
   
   Call cls.SetValue(CONST_REQ_PERIOD_ID, "REQ_PERIOD_ID")
   Call cls.SetValue(CONST_BUDGET_YEAR, "BUDGET_YEAR")
   Call cls.SetValue(CONST_REQ_FROM_DATE, "REQ_FROM_DATE")
   Call cls.SetValue(CONST_REQ_TO_DATE, "REQ_TO_DATE")
   Call cls.SetValue(CONST_CREATE_USER, "CREATE_USER")
   Call cls.SetValue(CONST_CREATE_DATETIME, "CREATE_DATETIME")
   Call cls.SetValue(CONST_UPDATE_USER, "UPDATE_USER")
   Call cls.SetValue(CONST_UPDATE_DATETIME, "UPDATE_DATETIME")
   
   
   
   ReDim pData(CONST_COL_COUNT - 1) As String

   For i = 1 To RowCount
      pData(CONST_SEQ_NUMBER) = i
      pData(CONST_BUDGET_YEAR) = cls.GetValue(CONST_BUDGET_YEAR)
      pData(CONST_REQ_FROM_DATE) = ThaiDate(cls.GetValue(CONST_REQ_FROM_DATE))
      pData(CONST_REQ_TO_DATE) = ThaiDate(cls.GetValue(CONST_REQ_TO_DATE))
      pData(CONST_CREATE_USER) = cls.GetValue(CONST_CREATE_USER)
      pData(CONST_CREATE_DATETIME) = ThaiDate(cls.GetValue(CONST_CREATE_DATETIME))
      pData(CONST_UPDATE_USER) = cls.GetValue(CONST_UPDATE_USER)
      pData(CONST_UPDATE_DATETIME) = ThaiDate(cls.GetValue(CONST_UPDATE_DATETIME))
      pData(CONST_REQ_PERIOD_ID) = cls.GetValue(CONST_REQ_PERIOD_ID)
      mCArray.Add pData
   Next i

   mCGridEX.Rebind
   LoadData = True
   
   If tmpRow > 0 Then GrdEX.row = tmpRow
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function


Private Sub FillData()
On Error GoTo ErrHandle

If mCArray.ItemCount > 0 Then
   If mScreenMode.Mode <> Add Then
   
     txtBudgetYear.Text = mCArray.data(GrdEX.RowIndex(GrdEX.row), CONST_BUDGET_YEAR)
     mskDate(0).Text = mCArray.data(GrdEX.RowIndex(GrdEX.row), CONST_REQ_FROM_DATE)
     mskDate(1).Text = mCArray.data(GrdEX.RowIndex(GrdEX.row), CONST_REQ_TO_DATE)
     mReqPeriodID = mCArray.data(GrdEX.RowIndex(GrdEX.row), CONST_REQ_PERIOD_ID)
   End If
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData")
   Err.Raise gErrhandler.LastErrNo, "FillData", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
Dim l_ColCount As Long
Dim l_GXColumns() As GXColumn
Dim l_TotalWidth As Long

Call Grid_Init_Default(GrdEX, False, True, True)

Call AddGridColumn(l_GXColumns, l_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
Call AddGridColumn(l_GXColumns, l_ColCount, jgexText, jgexEditNone, "ประจำปีงบประมาณ", 2, jgexAlignCenter)
Call AddGridColumn(l_GXColumns, l_ColCount, jgexText, jgexEditNone, "จากวันที่", 2, jgexAlignCenter)
Call AddGridColumn(l_GXColumns, l_ColCount, jgexText, jgexEditNone, "ถึงวันที่", 2, jgexAlignCenter)
Call AddGridColumn(l_GXColumns, l_ColCount, jgexText, jgexEditNone, "ผู้สร้าง", 2, jgexAlignLeft)
Call AddGridColumn(l_GXColumns, l_ColCount, jgexText, jgexEditNone, "วันที่สร้าง", 3, jgexAlignCenter)
Call AddGridColumn(l_GXColumns, l_ColCount, jgexText, jgexEditNone, "ผู้แก้ไข", 2, jgexAlignLeft)
Call AddGridColumn(l_GXColumns, l_ColCount, jgexText, jgexEditNone, "วันที่แก้ไข", 3, jgexAlignCenter)
l_TotalWidth = 16

Call CrateGrid(GrdEX, l_GXColumns, l_TotalWidth)

Set mCArray = New CgrdArray
Set mCGridEX = New CGridEX
Call mCArray.init(CONST_COL_COUNT)
Call mCGridEX.InitObject(GrdEX, mCArray, , False)

mCGridEX.AutoSortColumn = False
mCGridEX.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SET_ENABLE_UI(ByVal pBlnEnabled As Boolean, Optional ByVal pNameNotEnabled As String)
On Error GoTo ErrHandle
Dim UI As control

For Each UI In Controls
   If TypeOf UI Is SmartTextBox Then
      UI.enabled = pBlnEnabled
   ElseIf TypeOf UI Is CommandButton Then
      If Trim$(pNameNotEnabled) = UI.Name Then
         UI.enabled = Not pBlnEnabled
      Else
         UI.enabled = pBlnEnabled
      End If
   ElseIf TypeOf UI Is CheckBox Then
      UI.enabled = pBlnEnabled
   ElseIf TypeOf UI Is OptionButton Then
      UI.enabled = pBlnEnabled
   ElseIf TypeOf UI Is GridEx Then
      UI.enabled = pBlnEnabled
   End If
Next

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SET_ENABLE_UI")
   Err.Raise gErrhandler.LastErrNo, "SET_ENABLE_UI", gErrhandler.LastErrMsg
End Sub

Private Sub grdEx_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call FillData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdEX_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate0_GotFocus()
   Call SetHighLightMaskEdBox(mskDate(0))
End Sub

Private Sub mskDate1_GotFocus()
   Call SetHighLightMaskEdBox(mskDate(1))
End Sub



Private Sub manageObject(ByVal sMode As Enum_ScrMode)
On Error GoTo ErrHandle
Dim i As Long

If sMode = Add Then
   GrdEX.enabled = False
   txtBudgetYear.enabled = True
   txtBudgetYear.Locked = False
   mskDate(0).enabled = True
   mskDate(0).Text = gConstMskDate
   cmdCalen1(0).enabled = True
   mskDate(1).enabled = True
   mskDate(1).Text = gConstMskDate
   cmdCalen1(1).enabled = True
   
ElseIf sMode = edit Then
   GrdEX.enabled = False
   txtBudgetYear.enabled = False
   mskDate(0).enabled = True
   cmdCalen1(0).enabled = True
   mskDate(1).enabled = True
   cmdCalen1(1).enabled = True
   
ElseIf sMode = Initial Then
   GrdEX.enabled = False
   txtBudgetYear.enabled = False
   mskDate(0).enabled = False
   mskDate(0).Text = gConstMskDate
   cmdCalen1(0).enabled = False
   mskDate(1).enabled = False
   mskDate(1).Text = gConstMskDate
   cmdCalen1(1).enabled = False
   
Else 'Ready
   GrdEX.enabled = True
   txtBudgetYear.enabled = False
   mskDate(0).enabled = False
   cmdCalen1(0).enabled = False
   mskDate(1).enabled = False
   cmdCalen1(1).enabled = False
End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "manageButton")
   Err.Raise gErrhandler.LastErrNo, "manageButton", gErrhandler.LastErrMsg
End Sub


Private Sub manageButton(ByVal sMode As Enum_ScrMode)
On Error GoTo ErrHandle

If sMode = Add Then

   cmdAdd.Visible = True
   cmdAdd.enabled = False

   cmdEdit.Visible = False
   cmdDelete.Visible = False

   cmdSave.Visible = True
   cmdCancel.Visible = True
   cmdExit.Visible = False

ElseIf sMode = edit Then
   cmdAdd.Visible = False

   cmdEdit.Visible = True
   cmdEdit.enabled = False
   cmdDelete.Visible = False

   cmdSave.Visible = True
   cmdCancel.Visible = True
   cmdExit.Visible = False


ElseIf sMode = Initial Then
   cmdAdd.Visible = True
   cmdAdd.enabled = cBoolTag(cmdAdd.tag)

   cmdEdit.Visible = False
   cmdDelete.Visible = False

   cmdSave.Visible = False
   cmdCancel.Visible = False
   cmdExit.Visible = True
   cmdExit.enabled = True


Else 'Ready
   cmdAdd.Visible = True
   cmdAdd.enabled = cBoolTag(cmdAdd.tag)

   cmdEdit.Visible = True
   cmdEdit.enabled = cBoolTag(cmdEdit.tag)
   cmdDelete.Visible = True
   cmdDelete.enabled = cBoolTag(cmdDelete.tag)

   cmdSave.Visible = False
   cmdCancel.Visible = False
   cmdExit.Visible = True
   cmdExit.enabled = True

End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "manageButton")
   Err.Raise gErrhandler.LastErrNo, "manageButton", gErrhandler.LastErrMsg
End Sub



Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control

   For Each obj In Me
       If (TypeOf obj Is SmartTextBox) Then
           obj.Text = ""
       End If
   Next obj
   
   mskDate(0) = gConstMskDate
   mskDate(1) = gConstMskDate
   
   'mCGridEx.Refetch
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

