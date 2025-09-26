VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS807 
   Appearance      =   0  'Flat
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "กำหนดครั้งที่พิจจารณาเสนออนุมัติ"
   ClientHeight    =   7020
   ClientLeft      =   -690
   ClientTop       =   3345
   ClientWidth     =   15240
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7020
   ScaleWidth      =   15240
   ShowInTaskbar   =   0   'False
   Begin VB.Frame fraButtom 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "Frame4"
      Height          =   510
      Left            =   45
      TabIndex        =   13
      Top             =   6615
      Width           =   11445
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   375
         Left            =   4380
         TabIndex        =   7
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ยกเลิก"
         Height          =   375
         Left            =   10080
         TabIndex        =   9
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdSave 
         Caption         =   "บันทึก"
         Height          =   375
         Left            =   8640
         TabIndex        =   8
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "ลบ"
         Height          =   375
         Left            =   2880
         TabIndex        =   6
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdEdit 
         Caption         =   "แก้ไข"
         Height          =   375
         Left            =   1440
         TabIndex        =   5
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdAdd 
         Caption         =   "เพิ่ม"
         Height          =   375
         Left            =   0
         TabIndex        =   4
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "ออก"
         Height          =   375
         Left            =   10080
         TabIndex        =   10
         Top             =   45
         Width           =   1335
      End
   End
   Begin VB.Frame FraMain 
      BackColor       =   &H00FFFFFF&
      Height          =   6585
      Left            =   45
      TabIndex        =   11
      Top             =   0
      Width           =   11550
      Begin VB.Frame fraButton 
         BackColor       =   &H00D1F1F0&
         Height          =   1185
         Left            =   135
         TabIndex        =   14
         Top             =   5310
         Width           =   11310
         Begin EMS.SmartTextBox txtMark 
            Height          =   315
            Left            =   3510
            TabIndex        =   3
            Top             =   675
            Width           =   6765
            _ExtentX        =   11933
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   250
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
         Begin EMS.SmartTextBox txtTime 
            Height          =   315
            Left            =   6750
            TabIndex        =   2
            Top             =   270
            Width           =   915
            _ExtentX        =   1614
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxLength       =   2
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
         Begin EMS.SmartTextBox txtYear 
            Height          =   315
            Left            =   3510
            TabIndex        =   1
            Top             =   270
            Width           =   960
            _ExtentX        =   1693
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   9999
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
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ครั้งที่ "
            ForeColor       =   &H00C00000&
            Height          =   330
            Index           =   1
            Left            =   5265
            TabIndex        =   17
            Top             =   315
            Width           =   1500
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ประจำปีงบประมาณ "
            ForeColor       =   &H00C00000&
            Height          =   330
            Index           =   0
            Left            =   2025
            TabIndex        =   16
            Top             =   315
            Width           =   1500
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเหตุ "
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   2
            Left            =   1980
            TabIndex        =   15
            Top             =   720
            Width           =   1500
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   5505
         Left            =   135
         TabIndex        =   12
         Top             =   180
         Width           =   11310
         Begin GridEX20.GridEX GrdEX 
            Height          =   5010
            Left            =   0
            TabIndex        =   0
            Top             =   0
            Width           =   11310
            _ExtentX        =   19950
            _ExtentY        =   8837
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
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
            FormatStyle(1)  =   "frmEMSS807.frx":0000
            FormatStyle(2)  =   "frmEMSS807.frx":015C
            FormatStyle(3)  =   "frmEMSS807.frx":020C
            FormatStyle(4)  =   "frmEMSS807.frx":02C0
            FormatStyle(5)  =   "frmEMSS807.frx":0398
            FormatStyle(6)  =   "frmEMSS807.frx":0450
            ImageCount      =   0
            PrinterProperties=   "frmEMSS807.frx":0530
         End
      End
   End
End
Attribute VB_Name = "frmEMSS807"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS807"
Private Const SCREEN_ID = "EMSS807"
Private Const TITLE_NAME = "กำหนดครั้งที่พิจารณาเสนออนุมัติ"

Private errcode As Long

Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Private Const CONST_COL_COUNT = 9
Private Const CONST_NO = 0
Private Const CONST_YEAR = 1
Private Const CONST_TIME = 2
Private Const CONST_MARK = 3
Private Const CONST_USR_CRATE = 4
Private Const CONST_USR_DATE_CRATE = 5
Private Const CONST_USR_EDIT = 6
Private Const CONST_USR_DATE_EDIT = 7
Private Const CONST_CHK_EDIT_FLAG = 8


Private Type TypeMode
   Mode As Enum_ScrMode
End Type

Private mScreenMode As TypeMode
Private mOBJECT_CODE As String

Public Property Let gOBJECT_CODE(pData As String)
      mOBJECT_CODE = pData
End Property

Private Sub chkEditFlag_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
If KeyCode = vbKeyReturn Then
   'SendKeys "{TAB}"
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChkUsed_KeyDown")
   Err.Raise gErrhandler.LastErrNo, "ChkUsed_KeyDown", gErrhandler.LastErrMsg
End Sub

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
    If Not mLock.LockUI Then
        Exit Sub
    End If
   mScreenMode.Mode = Add
   Call bSetUI(mScreenMode.Mode)
   mLock.UnlockUI
   txtYear.SetFocus
   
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

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
    If Not mLock.LockUI Then
        Exit Sub
    End If
    mScreenMode.Mode = Initial
   Call bSetUI(mScreenMode.Mode)
   Call FillData
   mLock.UnlockUI
   If GrdEX.enabled Then GrdEX.SetFocus
   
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
Dim iRow As Long
If GrdEX.Row > 0 Then
   If mCArray.ItemCount > 0 Then
      iRow = GrdEX.Row
      If MsgBox(GetMsg(Delete_Data_Confirm, " ครั้งที่อนุมัตินี้ "), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
         If Not GetBeforeDelTimes Then
               GoTo BEFORE_EXIT
         End If
         If Not Delete_ToDB Then GoTo BEFORE_EXIT
         mCArray.Remove GrdEX.RowIndex(GrdEX.Row)
         Call ListOrderSeq
         mCGridEx.Rebind
         If GrdEX.ItemCount = 0 Then
            Call bSetUI(Initial)
         Else
           GrdEX.Row = iRow
         End If
         Call FillData
         Call Chk_Enable_Cmd
   End If
End If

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

Private Function GetBeforeDelTimes() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pData(2) As String
Dim sYear As String, sTime_No As String
Dim sMsgThai As String
Dim mServiceName As String
GetBeforeDelTimes = False


sYear = Trim$(txtYear.Text)
sTime_No = Trim$(txtTime.Text)

pSASD = gSaSc.SASDAlloc
If Not modUtil.SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sYear) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "TIMES_NO", sTime_No) Then GoTo BEFORE_EXIT

If gCurrBudgetEquipType = gBudgetEquipType.Gov_Code Then   ' ส่ง เฉพาะ นอกเงินทุน
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
End If
mServiceName = "E8_GetBeforeDelTimes"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
If rcode <= 0 Then
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
   sMsgThai = "ไม่พบข้อมูล"
   Call GetResMsg(0, GetMsg(No_Data_Found, sMsgThai), , vbInformation, MSG_TITLE_INFORMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

pData(0) = SASDGetValue(gSaSc, rcode, "COUNT_TIMES")

If val(pData(0)) > 0 Then
   sMsgThai = "ไม่สามารถลบข้อมูลได้  เนื่องจาก" & vbNewLine & "มีข้อมูลการพิจารณาเสนอ ในปีและครั้งที่ นี้แล้ว"
   Call GetResMsg(0, sMsgThai, , vbInformation, MSG_TITLE_INFORMATION)
   GoTo BEFORE_EXIT
End If

GetBeforeDelTimes = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetBeforeDelTimes")
   Err.Raise gErrhandler.LastErrNo, "GetBeforeDelTimes", gErrhandler.LastErrMsg
End Function

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
    Unload Me
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdExit_Click", gErrhandler.LastErrMsg
End Sub

Private Function Delete_ToDB() As Boolean
On Error GoTo ErrHandle

Dim pSASD As Long
Dim rcode As Long
Dim sYear  As String, sTime  As String
Dim sData As String

Delete_ToDB = False

sYear = Trim$(txtYear.Text)
sTime = Trim$(txtTime.Text)

pSASD = gSaSc.SASDAlloc
If Not modUtil.SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sYear) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "TIMES_NO", sTime) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
If gCurrBudgetEquipType = gBudgetEquipType.Gov_Code Then   ' ส่ง เฉพาะ นอกเงินทุน
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
End If
If Not modUtil.CallService(gSaSc, "E8_DelDefineTimes", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
If rcode <= 0 Then
   Call GetResMsg(ERR_CODE_DELETE_FAIL, , gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_DELETE_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

Delete_ToDB = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Delete_ToDB")
   Err.Raise gErrhandler.LastErrNo, "Delete_ToDB", gErrhandler.LastErrMsg
End Function


Private Sub ListOrderSeq()
On Error GoTo ErrHandle
Dim i As Long

For i = 1 To mCArray.ItemCount
   mCArray.data(i, CONST_NO) = i
Next

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ListOrderSeq")
   Err.Raise gErrhandler.LastErrNo, "ListOrderSeq", gErrhandler.LastErrMsg
End Sub

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
    If Not mLock.LockUI Then
        Exit Sub
    End If
   mScreenMode.Mode = Edit
   Call bSetUI(mScreenMode.Mode)
   Call FillData
   mLock.UnlockUI
   txtMark.SetFocus
   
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

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
    If Not mLock.LockUI Then
        Exit Sub
    End If
   Dim blnAdd As Boolean
   Dim sYear As String
   Dim sSequnce As String
   
   If mScreenMode.Mode = Add Then
      blnAdd = True
      sYear = Trim$(txtYear.Text)
      sSequnce = Trim$(txtTime.Text)
   Else
      blnAdd = False
      sYear = Trim$(mCArray.data(GrdEX.RowIndex(GrdEX.Row), CONST_YEAR))
      sSequnce = Trim$(mCArray.data(GrdEX.RowIndex(GrdEX.Row), CONST_TIME))
   End If
   If Not ValidateData Then GoTo BEFORE_EXIT
   If blnAdd Then
      If Not Insert_ToDB Then GoTo BEFORE_EXIT
   Else
      If Not Update_ToDB Then GoTo BEFORE_EXIT
   End If
   If Not LoadData(errcode) Then Call SET_ENABLE_UI(False, cmdExit.Name):    GoTo BEFORE_EXIT
   mScreenMode.Mode = Initial
   Call bSetUI(mScreenMode.Mode)
   Call Set_Focus_Grid(sYear, sSequnce)
   Call FillData
   Call Chk_Enable_Cmd
   mLock.UnlockUI
   If GrdEX.enabled Then GrdEX.SetFocus
   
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

Private Sub Set_Focus_Grid(ByVal sYear As String, ByVal sSequnce As String)
On Error GoTo ErrHandle
Dim i As Long

For i = 1 To mCArray.ItemCount
   If sYear = Trim$(mCArray.data(i, CONST_YEAR)) And sSequnce = Trim$(mCArray.data(i, CONST_TIME)) Then
      GrdEX.Row = i
      Exit For
   End If
Next

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Set_Focus_Grid")
   Err.Raise gErrhandler.LastErrNo, "Set_Focus_Grid", gErrhandler.LastErrMsg
End Sub

Private Function Insert_ToDB() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sYear As String, sTime As String, sCheck As String, sMark As String
Dim sData As String

Insert_ToDB = False

sYear = Trim$(txtYear.Text)
sTime = Trim$(txtTime.Text)
sMark = Trim$(txtMark.Text)


pSASD = gSaSc.SASDAlloc
If Not modUtil.SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sYear) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "TIMES_NO", sTime) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "REMARK", sMark) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "USER_LOGIN", gUserName) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
'If gCurrBudgetEquipType = gBudgetEquipType.Gov_Code Then   ' ส่ง เฉพาะ นอกเงินทุน  Splerk Mod ส่ง มาทุกครั้ง check ที่ Service
If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
'End If
If Not modUtil.CallService(gSaSc, "E8_InsDefineTimes", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
If Not SASDShow_Return_Insert(gSaSc, rcode) Then
   GoTo BEFORE_EXIT
End If

'If rcode <= 0 Then
'   Call GetResMsg(ERR_CODE_ADD_FAIL, , gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'   GoTo BEFORE_EXIT
'End If

'sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
'If val(sData) >= RET_INVALID_NOT_NULL Then
'   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
'   Call GetResMsg(ERR_CODE_ADD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
'   GoTo BEFORE_EXIT
'End If

Insert_ToDB = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Insert_ToDB")
   Err.Raise gErrhandler.LastErrNo, "Insert_ToDB", gErrhandler.LastErrMsg
End Function

Private Function Update_ToDB() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sYear As String, sTime As String, sCheck As String, sMark As String
Dim sReasonID As String
Dim sData As String

Update_ToDB = False

sYear = Trim$(txtYear.Text)
sTime = Trim$(txtTime.Text)
sMark = Trim$(txtMark.Text)

pSASD = gSaSc.SASDAlloc

If Not modUtil.SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sYear) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "TIMES_NO", sTime) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "REMARK", sMark) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "USER_LOGIN", gUserName) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
If gCurrBudgetEquipType = gBudgetEquipType.Gov_Code Then   ' ส่ง เฉพาะ นอกเงินทุน
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
End If
If Not modUtil.CallService(gSaSc, "E8_UpdDefineTimes", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
If rcode <= 0 Then
   Call GetResMsg(ERR_CODE_EDIT_FAIL, , gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_EDIT_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

Update_ToDB = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Update_ToDB")
   Err.Raise gErrhandler.LastErrNo, "Update_ToDB", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

ValidateData = False

If mScreenMode.Mode = Add Then
   If Trim$(txtYear.Text) = "" Then
      Call GetResMsg(ERR_CODE_DATA_NOT_NULL, "ประจำปีงบประมาณ", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtYear.SetFocus
      GoTo BEFORE_EXIT
   Else
      If Not IsNumeric(txtYear.Text) Or Len(txtYear.Text) <> 4 Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "ประจำปีงบประมาณ", " [YYYY]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtYear.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
End If

If Trim$(txtTime.Text) = "" Then
   Call GetResMsg(ERR_CODE_DATA_NOT_NULL, "ครั้งที่พิจารณาอนุมัติ", , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   txtTime.SetFocus
   GoTo BEFORE_EXIT
Else
   If Not CheckNumberFloating(txtTime.Text, "99") Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ครั้งที่พิจารณาอนุมัติ", " [ตัวเลขไม่เกิน 2 หลัก]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtTime.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If val(txtTime.Text) <= 0 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ครั้งที่พิจารณาอนุมัติ", vbNewLine & "[ ตัวเลขมากกว่า 0 ]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtTime.SetFocus
      GoTo BEFORE_EXIT
   End If
End If

If mScreenMode.Mode = Add Then
   If Check_Dup(Trim$(txtYear.Text), Trim$(txtTime.Text)) Then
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

Private Function Check_Dup(ByVal sYear As String, ByVal sSequnce As String) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Check_Dup = False
For i = 1 To mCArray.ItemCount
   If sYear = Trim$(mCArray.data(i, CONST_YEAR)) And sSequnce = Trim$(mCArray.data(i, CONST_TIME)) Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, "ครั้งที่พิจารณาอนุมัติ", " [99]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      Check_Dup = True
   End If
Next

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Check_Dup")
   Err.Raise gErrhandler.LastErrNo, "Check_Dup", gErrhandler.LastErrMsg
End Function

Private Sub Form_Activate()
    On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

    frmMain.lblScreenName.Caption = TITLE_NAME
    frmMain.cStatusBar1.FormNo = SCREEN_ID
    Call HideMainMenu(True)
    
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
   If Not mCGridEx Is Nothing Then Set mCGridEx = Nothing
   If Not mLock Is Nothing Then Set mLock = Nothing
   Set frmEMSS807 = Nothing
   Call ShowMainMenu(True)
   fraButton.BackColor = COLOR_TAB_PANEL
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
   Call SET_UI
   Call InitGrid
   '!!! Must Call ControlPermission Before InitForm_Stype !!!
   Call ControlPermission
   Call InitForm_Style(Me, True, True, True)

   Call bSetUI(mScreenMode.Mode)
   If Not LoadData(errcode) Then Call SET_ENABLE_UI(False, cmdExit.Name):    GoTo BEFORE_EXIT
   Call FillData
   Call Chk_Enable_Cmd
   
   Label1(0).BackColor = COLOR_TAB_PANEL
   Label1(1).BackColor = COLOR_TAB_PANEL
   Label1(2).BackColor = COLOR_TAB_PANEL
   fraButton.BackColor = COLOR_TAB_PANEL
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

Private Function ControlPermission() As Boolean
On Error GoTo ErrHandle
   Me.tag = mOBJECT_CODE
   cmdAdd.tag = gE8_CMD_ADD
   cmdEdit.tag = gE8_CMD_EDIT
   cmdDelete.tag = gE8_CMD_DELETE
   cmdSearch.tag = gE8_CMD_SERACH
'   Call SetTagPermission(Me, mOBJECT_CODE, True)


BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ControlPermission")
   Err.Raise gErrhandler.LastErrNo, "ControlPermission", gErrhandler.LastErrMsg
End Function

Private Sub Chk_Enable_Cmd()
On Error GoTo ErrHandle

If GrdEX.ItemCount > 0 Then
   If CheckFlagOrgCenter Then
      cmdEdit.enabled = cBoolTag(cmdEdit.tag)    'True
      cmdDelete.enabled = cBoolTag(cmdDelete.tag)    'True
   Else
      cmdAdd.enabled = False
      cmdEdit.enabled = False
      cmdDelete.enabled = False
   End If
Else
   If Not CheckFlagOrgCenter Then
      cmdAdd.enabled = False
   End If
   cmdEdit.enabled = False
   cmdDelete.enabled = False
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Chk_Enable_Cmd")
   Err.Raise gErrhandler.LastErrNo, "Chk_Enable_Cmd", gErrhandler.LastErrMsg
End Sub

Private Sub FillData()
On Error GoTo ErrHandle

If mCArray.ItemCount > 0 Then
   If mScreenMode.Mode <> Add Then
     txtYear.Text = mCArray.data(GrdEX.RowIndex(GrdEX.Row), CONST_YEAR)
     txtTime.Text = Format$(mCArray.data(GrdEX.RowIndex(GrdEX.Row), CONST_TIME), "#0")

     txtMark.Text = mCArray.data(GrdEX.RowIndex(GrdEX.Row), CONST_MARK)
   End If
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData")
   Err.Raise gErrhandler.LastErrNo, "FillData", gErrhandler.LastErrMsg
End Sub


Private Sub SET_ENABLE_UI(ByVal pBlnEnabled As Boolean, Optional ByVal pNameNotEnabled As String)
On Error GoTo ErrHandle
Dim UI As control

If Me Is Nothing Then GoTo BEFORE_EXIT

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
   ElseIf TypeOf UI Is GridEX Then
      UI.enabled = pBlnEnabled
   End If
Next

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SET_ENABLE_UI")
   Err.Raise gErrhandler.LastErrNo, "SET_ENABLE_UI", gErrhandler.LastErrMsg
End Sub

Private Function LoadData(ByRef errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
LoadData = False

mCArray.Clear

pSASD = gSaSc.SASDAlloc
If Not modUtil.SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT

If gCurrBudgetEquipType = gBudgetEquipType.Gov_Code Then   ' ส่ง เฉพาะ นอกเงินทุน
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
End If
If Not modUtil.CallService(gSaSc, "E8_LstDefineTimes", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
If rcode <= 0 Then
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
      '..............
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, "ROW_COUNT")
Rowcount = val(sData)

ReDim pData(CONST_COL_COUNT - 1) As String

For i = 0 To Rowcount - 1
   pData(CONST_NO) = i + 1
   pData(CONST_YEAR) = gSaSc.SASDGetValue(rcode, "BUDGET_YEAR" & "[" & i & "]")
   pData(CONST_TIME) = val(gSaSc.SASDGetValue(rcode, "TIMES_NO" & "[" & i & "]"))
   
   pData(CONST_MARK) = gSaSc.SASDGetValue(rcode, "REMARK" & "[" & i & "]")
   pData(CONST_USR_CRATE) = gSaSc.SASDGetValue(rcode, "CREATE_USER" & "[" & i & "]")
   pData(CONST_USR_DATE_CRATE) = gSaSc.SASDGetValue(rcode, "CREATE_DATETIME" & "[" & i & "]")
   pData(CONST_USR_EDIT) = gSaSc.SASDGetValue(rcode, "UPDATE_USER" & "[" & i & "]")
   pData(CONST_USR_DATE_EDIT) = gSaSc.SASDGetValue(rcode, "UPDATE_DATETIME" & "[" & i & "]")

   pData(CONST_USR_DATE_CRATE) = ThaiDate(pData(CONST_USR_DATE_CRATE))
   pData(CONST_USR_DATE_EDIT) = ThaiDate(pData(CONST_USR_DATE_EDIT))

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

Private Sub SET_UI()
On Error GoTo ErrHandle

FraMain.Left = 100
fraButtom.Left = 100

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

Call Grid_Init_Default(GrdEX, False, True, True)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบประมาณ", 3, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ครั้งที่", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุ", 5, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้สร้าง", 3, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่สร้าง", 3, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้แก้ไข", 3, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่แก้ไข", 3, jgexAlignCenter)

'Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ID", 0, jgexAlignCenter, jgexNoButton, , False)
'Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "CHECK USED", 0, jgexAlignCenter, jgexNoButton, , False)
m_TotalWidth = 19

Call CrateGrid(GrdEX, m_GXColumns, m_TotalWidth)

Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray
Call mCArray.init(9)
Call mCGridEx.InitObject(GrdEX, mCArray, , False)

mCGridEx.ColumnFormat(CONST_NO + 1) = cfNumeric
mCGridEx.ColumnFormat(CONST_YEAR + 1) = cfNone
mCGridEx.ColumnFormat(CONST_TIME + 1) = cfNumber
mCGridEx.ColumnFormat(CONST_MARK + 1) = cfNone
mCGridEx.ColumnFormat(CONST_USR_CRATE + 1) = cfNone
mCGridEx.ColumnFormat(CONST_USR_DATE_CRATE + 1) = cfNone
mCGridEx.ColumnFormat(CONST_USR_EDIT + 1) = cfNone
mCGridEx.ColumnFormat(CONST_USR_DATE_EDIT + 1) = cfNone
mCGridEx.AutoSortColumn = False
mCGridEx.NotColumnResize = True


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub bSetUI(enScrMode As Enum_ScrMode)
On Error GoTo ErrHandle
Dim UI As control
Select Case enScrMode
   Case Enum_ScrMode.Initial
   
      cmdAdd.Visible = True
      cmdEdit.Visible = True
      cmdDelete.Visible = True
      cmdSearch.Visible = False
      If CheckFlagOrgCenter Then
         cmdAdd.enabled = cBoolTag(cmdAdd.tag)   'True
      Else
         cmdAdd.enabled = False
      End If
      If GrdEX.ItemCount > 0 Then
         If CheckFlagOrgCenter Then
            cmdEdit.enabled = cBoolTag(cmdEdit.tag)     'True
            cmdDelete.enabled = cBoolTag(cmdDelete.tag)    'True
         Else
            cmdEdit.enabled = False
            cmdDelete.enabled = False
         End If
      Else
         cmdEdit.enabled = False
         cmdDelete.enabled = False
      End If
      cmdSave.Visible = False
      cmdCancel.Visible = False
      cmdExit.Visible = True
      GrdEX.enabled = True
      For Each UI In Controls
         If TypeOf UI Is SmartTextBox Then
            UI.Locked = True
            UI.TabStop = False
            UI.Text = ""
            UI.tag = ""
         ElseIf TypeOf UI Is CheckBox Then
               UI.enabled = False
               UI.TabStop = False
               UI.value = 0
         End If
      Next
      
   Case Enum_ScrMode.Add
      cmdAdd.enabled = False
      cmdEdit.Visible = False
      cmdDelete.Visible = False
      cmdSearch.Visible = False
      cmdSave.Visible = True
      cmdCancel.Visible = True
      cmdExit.Visible = False
      GrdEX.enabled = False
      For Each UI In Controls
         If TypeOf UI Is SmartTextBox Then
               UI.Locked = False
               UI.TabStop = True
               UI.Text = ""
               UI.tag = ""
         ElseIf TypeOf UI Is CheckBox Then
               UI.enabled = True
               UI.TabStop = True
               UI.value = 0
         End If
      Next
   Case Enum_ScrMode.Edit
      cmdAdd.Visible = False
      cmdEdit.enabled = False
      cmdDelete.Visible = False
      cmdSearch.Visible = False
      cmdSave.Visible = True
      cmdCancel.Visible = True
      cmdExit.Visible = False
      GrdEX.enabled = False
      For Each UI In Controls
         If TypeOf UI Is SmartTextBox Then
            If UI.Name = txtYear.Name Or UI.Name = txtTime.Name Then
               UI.Locked = True
               UI.TabStop = False
            Else
               UI.Locked = False
               UI.TabStop = True
               End If
            Else
                 If TypeOf UI Is CheckBox Then
                        UI.enabled = True
                        UI.TabStop = True
                  End If
            End If

         
      Next
      
End Select

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "bSetUI")
   Err.Raise gErrhandler.LastErrNo, "bSetUI", gErrhandler.LastErrMsg
End Sub

Private Sub grdEX_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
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
   Call gErrhandler.LogError(MODULE_NAME, "GrdEx_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub TxtMark_GotFocus()
On Error GoTo ErrHandle


Call SetHighLightTextBox(txtMark)


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMark_GotFocus")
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
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
