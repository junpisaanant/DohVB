VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS502 
   Appearance      =   0  'Flat
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7095
   ClientLeft      =   1155
   ClientTop       =   1770
   ClientWidth     =   12045
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7095
   ScaleWidth      =   12045
   ShowInTaskbar   =   0   'False
   Begin VB.Frame fraButtom 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "Frame4"
      Height          =   510
      Left            =   90
      TabIndex        =   12
      Top             =   6660
      Width           =   11625
      Begin VB.CommandButton cmdAdd 
         Caption         =   "เพิ่ม"
         Height          =   375
         Left            =   0
         TabIndex        =   4
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdEdit 
         Caption         =   "แก้ไข"
         Height          =   375
         Left            =   1350
         TabIndex        =   5
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "ลบ"
         Height          =   375
         Left            =   2700
         TabIndex        =   6
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdSave 
         Caption         =   "บันทึก"
         Height          =   375
         Left            =   8775
         TabIndex        =   7
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ยกเลิก"
         Height          =   375
         Left            =   10125
         TabIndex        =   8
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "ออก"
         Height          =   375
         Left            =   10170
         TabIndex        =   9
         Top             =   45
         Width           =   1335
      End
   End
   Begin VB.Frame fraMain 
      BackColor       =   &H00FFFFFF&
      Height          =   6630
      Left            =   45
      TabIndex        =   10
      Top             =   45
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
         Height          =   1005
         Left            =   180
         TabIndex        =   13
         Top             =   5415
         Width           =   11085
         Begin VB.CommandButton cmdCalen1 
            Height          =   315
            Left            =   5580
            Picture         =   "frmEMSS502.frx":0000
            Style           =   1  'Graphical
            TabIndex        =   15
            TabStop         =   0   'False
            Top             =   570
            Width           =   375
         End
         Begin VB.CommandButton cmdCalen2 
            Height          =   315
            Left            =   7695
            Picture         =   "frmEMSS502.frx":0700
            Style           =   1  'Graphical
            TabIndex        =   14
            TabStop         =   0   'False
            Top             =   570
            Width           =   375
         End
         Begin EMS.SmartTextBox txtYear 
            Height          =   315
            Left            =   4410
            TabIndex        =   1
            Top             =   225
            Width           =   915
            _ExtentX        =   1614
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin MSMask.MaskEdBox mskDateFrom 
            Height          =   285
            Left            =   4410
            TabIndex        =   2
            Top             =   585
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   503
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDateTo 
            Height          =   285
            Left            =   6525
            TabIndex        =   3
            Top             =   585
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   503
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ประจำปี "
            ForeColor       =   &H00FF0000&
            Height          =   330
            Left            =   1890
            TabIndex        =   18
            Top             =   270
            Width           =   2445
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "จากวันที่ "
            ForeColor       =   &H00FF0000&
            Height          =   330
            Left            =   2475
            TabIndex        =   17
            Top             =   630
            Width           =   1860
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง "
            ForeColor       =   &H00FF0000&
            Height          =   330
            Left            =   4635
            TabIndex        =   16
            Top             =   630
            Width           =   1860
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "รายการ"
         Height          =   6315
         Left            =   90
         TabIndex        =   11
         Top             =   180
         Width           =   11355
         Begin GridEX20.GridEX grdEX 
            Height          =   4965
            Left            =   180
            TabIndex        =   0
            Top             =   180
            Width           =   11040
            _ExtentX        =   19473
            _ExtentY        =   8758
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
            FormatStyle(1)  =   "frmEMSS502.frx":0E00
            FormatStyle(2)  =   "frmEMSS502.frx":0F5C
            FormatStyle(3)  =   "frmEMSS502.frx":100C
            FormatStyle(4)  =   "frmEMSS502.frx":10C0
            FormatStyle(5)  =   "frmEMSS502.frx":1198
            FormatStyle(6)  =   "frmEMSS502.frx":1250
            ImageCount      =   0
            PrinterProperties=   "frmEMSS502.frx":1330
         End
         Begin VB.Shape Shape1 
            BackColor       =   &H00000000&
            BackStyle       =   1  'Opaque
            BorderColor     =   &H00000000&
            FillColor       =   &H00FFFFFF&
            FillStyle       =   0  'Solid
            Height          =   5145
            Left            =   90
            Top             =   90
            Width           =   11220
         End
      End
      Begin VB.Shape Shape2 
         BackColor       =   &H00D1F1F0&
         BackStyle       =   1  'Opaque
         BorderStyle     =   0  'Transparent
         Height          =   465
         Left            =   90
         Top             =   405
         Width           =   11310
      End
   End
End
Attribute VB_Name = "frmEMSS502"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS502"
Private Const SCREEN_ID = "EMSS502-C"
Private Const TITLE_NAME = "กำหนดเวลาบันทึกแผนขอซ่อมปรับปรุงสภาพประจำปี"

Private errcode As Long

Private mCArray As CGrdArray
Private mCGridEx As CGridEX

Private Const CONST_COL_COUNT = 8
Private Const CONST_NO = 0
Private Const CONST_BUDGET_YEAR = 1
Private Const CONST_DATE_FROM = 2
Private Const CONST_DATE_TO = 3
Private Const CONST_USR_CREATE = 4
Private Const CONST_USR_CREATE_DATE = 5
Private Const CONST_USR_UPDATE = 6
Private Const CONST_USR_UPDATE_DATE = 7



Private Type TypeMode
   Mode As Enum_ScrMode
End Type
Private mScreenMode As TypeMode

'Dim mIn_Out As String

Private mRowAmount As Long
Private mServiceName As String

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



Private Sub cmdCalen1_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call ClickCalendar(mskDateFrom)
If Not mLock Is Nothing Then mLock.UnlockUI
If mskDateFrom.Enabled Then mskDateFrom.SetFocus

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

Private Sub cmdCalen2_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call ClickCalendar(mskDateTo)
If Not mLock Is Nothing Then mLock.UnlockUI
If mskDateTo.Enabled Then mskDateTo.SetFocus


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCalen2_Click")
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
   Call bSetUI(Initial)
   Call FillData
   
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

If grdEX.row > 0 Then
   If mCArray.ItemCount > 0 Then
      iRow = grdEX.row
      If MsgBox(GetMsg(Delete_Data_Confirm, "กำหนดช่วงเวลาซ่อมปรับปรุงสภาพ"), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
         If Not Delete_ToDB Then GoTo BEFORE_EXIT
         mCArray.Remove grdEX.RowIndex(grdEX.row)
         Call ListOrderSeq
         mCGridEx.Rebind
         If grdEX.ItemCount = 0 Then
            Call bSetUI(Initial)
         Else
           grdEX.row = iRow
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
   err.Raise gErrhandler.LastErrNo, "ListOrderSeq", gErrhandler.LastErrMsg
End Sub

Private Function Delete_ToDB() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sYear As String
Dim sData As String

Delete_ToDB = False
sYear = Trim$(mCArray.data(grdEX.RowIndex(grdEX.row), CONST_BUDGET_YEAR))

pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", sYear) Then GoTo BEFORE_EXIT

mServiceName = "E5_DelSetPeriod"
If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
   GoTo BEFORE_EXIT
End If

If rcode <= 0 Then
   Call GetResMsg(ERR_CODE_DELETE_FAIL, , mServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSASc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_INVALID_PRECONDITION Or val(sData) = RET_DUPLICATE_DATA Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG_TH")
   Call GetResMsg(0, GetMsg(Delete_Data_Fail, sData), , vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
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
   
'   Dim lstr As String
'   lstr = GetBudgetYear(mskDateFrom.Text)
   
   mScreenMode.Mode = Edit
   Call bSetUI(mScreenMode.Mode)
   Call FillData
   mLock.UnlockUI
   mskDateFrom.SetFocus
   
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
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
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

Dim blnAdd As Boolean
Dim sYear As String

If mScreenMode.Mode = Add Then
   blnAdd = True
   sYear = Trim$(txtYear.Text)
Else
   blnAdd = False
   sYear = Trim$(mCArray.data(grdEX.RowIndex(grdEX.row), CONST_BUDGET_YEAR))
End If

If Not ValidateData Then GoTo BEFORE_EXIT
If blnAdd = True Then
   If Not Insert_ToDB Then GoTo BEFORE_EXIT
Else
   If Not Update_ToDB Then GoTo BEFORE_EXIT
End If
If Not LoadData(errcode) Then Call SET_ENABLE_UI(False, cmdExit.name):    GoTo BEFORE_EXIT
mScreenMode.Mode = Initial
Call bSetUI(mScreenMode.Mode)
'Call Set_Focus_Grid(blnAdd, syear)
Call FillData
Call Chk_Enable_Cmd
mLock.UnlockUI
If grdEX.Enabled Then grdEX.SetFocus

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

Private Function Insert_ToDB() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sYear As String, sDateFrom As String, sDateTo As String
Dim sData As String
Dim sDataThai As String

Insert_ToDB = False

sYear = Trim$(txtYear.Text)
sDateFrom = DateDMY2YMD(Trim$(mskDateFrom.Text))
sDateTo = DateDMY2YMD(Trim$(mskDateTo.Text))

pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", sYear) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "DATE_FROM", sDateFrom) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "DATE_TO", sDateTo) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "USER_LOGIN", gUserName) Then GoTo BEFORE_EXIT

mServiceName = "E5_InsSetPeriod"
If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
   GoTo BEFORE_EXIT
End If

If rcode <= 0 Then
   Call GetResMsg(ERR_CODE_ADD_FAIL, , mServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSASc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DUPLICATE_DATA Then
   sData = gSASc.SASDGetValue(rcode, RET_MSG)
   sDataThai = gSASc.SASDGetValue(rcode, RET_MSG_TH)
   Call GetResMsg(0, GetMsg(Add_Data_Fail, vbNewLine & sDataThai), sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
ElseIf val(sData) = RET_INVALID_PRECONDITION Then
   sData = gSASc.SASDGetValue(rcode, RET_MSG)
   sDataThai = gSASc.SASDGetValue(rcode, RET_MSG_TH)
   Call GetResMsg(0, GetMsg(Add_Data_Fail, vbNewLine & sDataThai), sData, vbCritical, MSG_TITLE_CRITICAL)
   mLock.UnlockUI
   mskDateFrom.SetFocus
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_ADD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

Insert_ToDB = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Insert_ToDB")
   err.Raise gErrhandler.LastErrNo, "Insert_ToDB", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim lngResult As Long
ValidateData = False

If Not Validate_Year(txtYear, True) Then
      mLock.UnlockUI
      txtYear.SetFocus
      GoTo BEFORE_EXIT
End If


If mskDateFrom.Text = "__/__/____" Then
   Call GetResMsg(0, GetMsg(Missing_Data, "วันที่ จาก"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   mskDateFrom.SetFocus
   GoTo BEFORE_EXIT
Else
   If Not Validate_Date(mskDateFrom.Text, True, , "วันที่ จาก", , False) Then
      mLock.UnlockUI
      mskDateFrom.SetFocus
      GoTo BEFORE_EXIT
   End If
End If

If mskDateTo.Text = "__/__/____" Then
   Call GetResMsg(0, GetMsg(Missing_Data, "วันที่ ถึง"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   mskDateTo.SetFocus
   GoTo BEFORE_EXIT
Else
   If Not Validate_Date(mskDateTo.Text, True, , "วันที่ ถึง", , False) Then
      mLock.UnlockUI
      mskDateTo.SetFocus
      GoTo BEFORE_EXIT
   End If
End If


If DateCompare(mskDateFrom.Text, mskDateTo.Text) < 0 Then
   Call GetResMsg(0, "ข้อมูลไม่ถูกต้องวันที่ จาก มากกว่า ถึง", , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   mskDateFrom.SetFocus
   GoTo BEFORE_EXIT
End If

   
' ไม่ Fix ว่าต้องกำหนด ช่วงเวลาขอซ่อมปรับปรุงสภาพ ต้องในช่วงปีงบประมาณเท่านั้น
' แต่กำหนด ช่วงเวลาแต่ละปีงบประมาณ ไม่ให้ เหลื่อมกัน
'If Not Check_PeriodFrom(txtYear.Text, mskDateFrom.Text) Then
'   Call GetResMsg(0, GetMsg(No_Data_Match, "", "วันที่จาก ไม่อยู่ในช่วงปีงบประมาณ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'   mLock.UnlockUI
'   mskDateFrom.SetFocus
'   GoTo BEFORE_EXIT
'End If

'If Not Check_PeriodTo(txtYear.Text, mskDateTo.Text) Then
'   Call GetResMsg(0, GetMsg(No_Data_Match, "", "วันที่ถึง ไม่อยู่ในช่วงปีงบประมาณ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'   mLock.UnlockUI
'   mskDateTo.SetFocus
'   GoTo BEFORE_EXIT
'End If

If mScreenMode.Mode = Add Then
   Dim i As Integer
   Dim sYear As String
   For i = 1 To grdEX.ItemCount
      sYear = Trim$(mCArray.data(grdEX.RowIndex(i), CONST_BUDGET_YEAR))
      If sYear = Trim(txtYear.Text) Then
         Call GetResMsg(ERR_CODE_ADD_FAIL, " เนื่องจากพบปีงบประมาณ " & sYear & " ในระบบ", , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtYear.Enabled Then txtYear.SetFocus
         GoTo BEFORE_EXIT
      End If
   Next i
End If

'If Not Validate_Date_InYear(mskDateFrom.Text, txtYear.Text) Then
'   mLock.UnlockUI
'   mskDateFrom.SetFocus
'   GoTo BEFORE_EXIT
'End If
'
'If Not Validate_Date_InYear(mskDateTo.Text, txtYear.Text) Then
'   mLock.UnlockUI
'   mskDateTo.SetFocus
'   GoTo BEFORE_EXIT
'End If

ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Public Function Validate_Date_InYear(ByVal pData As String, ByVal pBudgetYear As String) As Boolean
   On Error GoTo ErrHandle
   Dim lBudgetYear As Long
   Dim lYear As Long
   Dim lMonth As Long
   Dim lDay As Long
   Validate_Date_InYear = False
   
   If Trim$(pBudgetYear) = "" Then
      Call GetResMsg(ERR_CODE_DATA_NOT_NULL, "ช่วงประจำปี", , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   Else
      If Not IsNumeric(pBudgetYear) Or Len(pBudgetYear) <> 4 Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "ช่วงประจำปี", " [ตัวเลข 4 หลัก]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
      If val(Trim$(pBudgetYear)) < val(gConstYearLimit) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "ช่วงประจำปี", " [YYYY ไม่น้อยกว่า " & gConstYearLimit & "]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
   End If

   lBudgetYear = val(pBudgetYear)
   lYear = val(Right$(pData, 4))
   lMonth = val(mID(pData, 4, 2))
   lDay = val(Left$(pData, 2))
   
   If lMonth >= 10 Then
      lYear = lYear + 1
   End If
   
   If lBudgetYear <> lYear Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "", vbNewLine & "[DD/MM/YYYY พ.ศ. ไม่ใช่วันที่ ในช่วงประจำปี " & lBudgetYear & "]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   Validate_Date_InYear = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Date_InYear")
   err.Raise gErrhandler.LastErrNo, "Validate_Date_InYear", gErrhandler.LastErrMsg
End Function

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
   err.Raise gErrhandler.LastErrNo, "Check_PeriodFrom", gErrhandler.LastErrMsg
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
   err.Raise gErrhandler.LastErrNo, "Check_PeriodTo", gErrhandler.LastErrMsg
End Function


Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

    frmMain.lblScreenName.Caption = TITLE_NAME
    frmMain.cStatusBar1.FormNo = SCREEN_ID
    Call HideMainMenu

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
    Set frmEMSS502 = Nothing
    Call ShowMainMenu
    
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

   Me.tag = SCREEN_ID
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"

   mScreenMode.Mode = Initial
   Call SET_UI
   Call initGrid
   Call InitForm_Style(Me, True, True, True)
   If Not LoadData(errcode) Then Call SET_ENABLE_UI(False, cmdExit.name):    GoTo BEFORE_EXIT
   Call bSetUI(mScreenMode.Mode)
   Call FillData
   Call Chk_Enable_Cmd

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Chk_Enable_Cmd()
On Error GoTo ErrHandle

If grdEX.ItemCount > 0 Then
   cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
   cmdDelete.Enabled = cBoolTag(cmdDelete.tag)
Else
   cmdEdit.Enabled = False
   cmdDelete.Enabled = False
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Chk_Enable_Cmd")
   err.Raise gErrhandler.LastErrNo, "Chk_Enable_Cmd", gErrhandler.LastErrMsg
End Sub

Private Function LoadData(ByRef errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim rowCount As Long
Dim sData As String
Dim pDate() As String
Dim i As Long
LoadData = False

mCArray.Clear

pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

mServiceName = "E5_LstSetPeriod"
If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
   GoTo BEFORE_EXIT
End If
If rcode <= 0 Then
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSASc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
      '..............
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

sData = gSASc.SASDGetValue(rcode, "ROW_COUNT")
rowCount = val(sData)

ReDim pData(CONST_COL_COUNT - 1) As String

For i = 0 To rowCount - 1
   pData(CONST_NO) = i + 1
   pData(CONST_BUDGET_YEAR) = gSASc.SASDGetValue(rcode, "BUDGET_YEAR" & "[" & i & "]")
   pData(CONST_DATE_FROM) = gSASc.SASDGetValue(rcode, "DATE_FROM" & "[" & i & "]")
   pData(CONST_DATE_TO) = gSASc.SASDGetValue(rcode, "DATE_TO" & "[" & i & "]")
   pData(CONST_USR_CREATE) = gSASc.SASDGetValue(rcode, "CREATE_USER" & "[" & i & "]")
   pData(CONST_USR_CREATE_DATE) = gSASc.SASDGetValue(rcode, "CREATE_DATETIME" & "[" & i & "]")
   pData(CONST_USR_UPDATE) = gSASc.SASDGetValue(rcode, "UPDATE_USER" & "[" & i & "]")
   pData(CONST_USR_UPDATE_DATE) = gSASc.SASDGetValue(rcode, "UPDATE_DATETIME" & "[" & i & "]")
   
   pData(CONST_USR_CREATE_DATE) = ThaiDate(pData(CONST_USR_CREATE_DATE))
   pData(CONST_USR_UPDATE_DATE) = ThaiDate(pData(CONST_USR_UPDATE_DATE))
   pData(CONST_DATE_FROM) = ThaiDate(pData(CONST_DATE_FROM), True)
   pData(CONST_DATE_TO) = ThaiDate(pData(CONST_DATE_TO), True)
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

Private Sub FillData()
On Error GoTo ErrHandle

If mCArray.ItemCount > 0 Then
   If mScreenMode.Mode <> Add And grdEX.row >= 0 Then
   
     txtYear.Text = mCArray.data(grdEX.RowIndex(grdEX.row), CONST_BUDGET_YEAR)
     mskDateFrom.Text = mCArray.data(grdEX.RowIndex(grdEX.row), CONST_DATE_FROM)
     mskDateTo.Text = mCArray.data(grdEX.RowIndex(grdEX.row), CONST_DATE_TO)
     
   End If
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData")
   err.Raise gErrhandler.LastErrNo, "FillData", gErrhandler.LastErrMsg
End Sub

Private Sub SET_UI()
On Error GoTo ErrHandle

fraMain.Left = 100
fraButtom.Left = 100

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SET_UI")
   err.Raise gErrhandler.LastErrNo, "SET_UI", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
Dim l_ColCount As Long
Dim l_GXColumns() As GXColumn
Dim l_TotalWidth As Long

Call Grid_Init_Default(grdEX, False, True, True)

Call AddGridColumn(l_GXColumns, l_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
Call AddGridColumn(l_GXColumns, l_ColCount, jgexText, jgexEditNone, "ประจำปีงบประมาณ", 2, jgexAlignCenter)
Call AddGridColumn(l_GXColumns, l_ColCount, jgexText, jgexEditNone, "จากวันที่", 2, jgexAlignCenter)
Call AddGridColumn(l_GXColumns, l_ColCount, jgexText, jgexEditNone, "ถึงวันที่", 2, jgexAlignCenter)
Call AddGridColumn(l_GXColumns, l_ColCount, jgexText, jgexEditNone, "ผู้สร้าง", 2, jgexAlignLeft)
Call AddGridColumn(l_GXColumns, l_ColCount, jgexText, jgexEditNone, "วันที่สร้าง", 3, jgexAlignCenter)
Call AddGridColumn(l_GXColumns, l_ColCount, jgexText, jgexEditNone, "ผู้แก้ไข", 2, jgexAlignLeft)
Call AddGridColumn(l_GXColumns, l_ColCount, jgexText, jgexEditNone, "วันที่แก้ไข", 3, jgexAlignCenter)
l_TotalWidth = 15

Call CrateGrid(grdEX, l_GXColumns, l_TotalWidth)

Set mCArray = New CGrdArray
Set mCGridEx = New CGridEX
Call mCArray.init(8)
Call mCGridEx.InitObject(grdEX, mCArray, , False)

mCGridEx.ColumnFormat(CONST_NO + 1) = cfNumeric
mCGridEx.ColumnFormat(CONST_DATE_FROM + 1) = cfNone ' cfdate
mCGridEx.ColumnFormat(CONST_DATE_TO + 1) = cfNone ' cfdate
mCGridEx.ColumnFormat(CONST_USR_CREATE + 1) = cfNone '
mCGridEx.ColumnFormat(CONST_USR_CREATE_DATE + 1) = cfNone
mCGridEx.ColumnFormat(CONST_USR_UPDATE + 1) = cfNone
mCGridEx.ColumnFormat(CONST_USR_UPDATE_DATE + 1) = cfNone
mCGridEx.AutoSortColumn = False
mCGridEx.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SET_ENABLE_UI(ByVal pBlnEnabled As Boolean, Optional ByVal pNameNotEnabled As String)
On Error GoTo ErrHandle
Dim UI As control

For Each UI In Me
   If TypeOf UI Is SmartTextBox Then
      UI.Enabled = pBlnEnabled
   ElseIf TypeOf UI Is CommandButton Then
      If Trim$(pNameNotEnabled) = UI.name Then
         UI.Enabled = Not pBlnEnabled
      Else
         UI.Enabled = pBlnEnabled
      End If
   ElseIf TypeOf UI Is CheckBox Then
      UI.Enabled = pBlnEnabled
   ElseIf TypeOf UI Is OptionButton Then
      UI.Enabled = pBlnEnabled
   ElseIf TypeOf UI Is GridEX Then
      UI.Enabled = pBlnEnabled
   End If
Next

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SET_ENABLE_UI")
   err.Raise gErrhandler.LastErrNo, "SET_ENABLE_UI", gErrhandler.LastErrMsg
End Sub

Private Function bSetUI(enScrMode As Enum_ScrMode) As Boolean
On Error GoTo ErrHandle
Dim UI As control
   Select Case enScrMode
      Case Enum_ScrMode.Initial
         cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
         cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
         cmdAdd.Visible = True
         cmdEdit.Visible = True
         cmdDelete.Visible = True
         cmdSave.Visible = False
         cmdCancel.Visible = False
         cmdExit.Visible = True
         
         If grdEX.ItemCount > 0 Then
            cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
            cmdDelete.Enabled = cBoolTag(cmdDelete.tag)
         Else
            cmdEdit.Enabled = False
            cmdDelete.Enabled = False
         End If
         
         grdEX.Enabled = True
         For Each UI In Controls
            If TypeOf UI Is SmartTextBox Then
               UI.Locked = True
               UI.TabStop = False
               UI.Text = ""
               UI.tag = ""
            ElseIf TypeOf UI Is CheckBox Then
               UI.Enabled = False
               UI.TabStop = False
               UI.value = 0
            ElseIf UI.name = mskDateFrom.name Or _
                        UI.name = mskDateTo.name Then
                  UI.Text = "__/__/____"
                  UI.Enabled = False
            ElseIf TypeOf UI Is CommandButton Then
               If UI.name = cmdCalen1.name Or UI.name = cmdCalen2.name Then
                  UI.Enabled = False
               End If
            End If
         Next
         
      Case Enum_ScrMode.Add
         cmdAdd.Enabled = False
         cmdEdit.Visible = False
         cmdDelete.Visible = False
         cmdSave.Visible = True
         cmdCancel.Visible = True
         cmdExit.Visible = False
         grdEX.Enabled = False
         For Each UI In Controls
            If TypeOf UI Is SmartTextBox Then
                  UI.Locked = False
                  UI.TabStop = True
                  UI.Text = ""
                  UI.tag = ""
            ElseIf UI.name = mskDateFrom.name Or _
                        UI.name = mskDateTo.name Then
                  UI.Text = "__/__/____"
                  UI.Enabled = True
                  UI.TabStop = True
            ElseIf TypeOf UI Is CommandButton Then
                  If UI.name = cmdCalen1.name Or UI.name = cmdCalen2.name Then
                           UI.Enabled = True
                  End If
            End If
         Next
         
      Case Enum_ScrMode.Edit
      
         cmdAdd.Visible = False
         cmdEdit.Enabled = False
         cmdDelete.Visible = False
         cmdSave.Visible = True
         cmdCancel.Visible = True
         cmdExit.Visible = False
         grdEX.Enabled = False
         For Each UI In Controls
            If TypeOf UI Is SmartTextBox Then
               If UI.name <> txtYear.name Then
                  UI.Locked = False
                  UI.TabStop = True
               Else
                  UI.Locked = True
                  UI.TabStop = False
               End If
            ElseIf UI.name = mskDateFrom.name Or _
                        UI.name = mskDateTo.name Then
                  UI.Enabled = True
            ElseIf TypeOf UI Is CommandButton Then
                  If UI.name = cmdCalen1.name Or UI.name = cmdCalen2.name Then
                     UI.Enabled = True
                  End If
            End If
         Next
         
   End Select
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "bSetUI")
   err.Raise gErrhandler.LastErrNo, "bSetUI", gErrhandler.LastErrMsg
End Function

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
   Call gErrhandler.LogError(MODULE_NAME, "grdEX_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDateFrom_GotFocus()
   Call SetHighLightMaskEdBox(mskDateFrom)
End Sub

Private Sub mskDateTo_GotFocus()
   Call SetHighLightMaskEdBox(mskDateTo)
End Sub

Private Function Update_ToDB() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sYear As String, sDateFrom As String, sDateTo As String
Dim sData As String
Dim sDataThai As String

Update_ToDB = False
sYear = Trim$(mCArray.data(grdEX.RowIndex(grdEX.row), CONST_BUDGET_YEAR))
sDateFrom = DateDMY2YMD(Trim$(mskDateFrom.Text))
sDateTo = DateDMY2YMD(Trim$(mskDateTo.Text))

pSASD = gSASc.SASDAlloc

If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", sYear) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "DATE_FROM", sDateFrom) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "DATE_TO", sDateTo) Then GoTo BEFORE_EXIT

mServiceName = "E5_UpdSetPeriod"
If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
   GoTo BEFORE_EXIT
End If

If rcode <= 0 Then
   Call GetResMsg(ERR_CODE_EDIT_FAIL, , mServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSASc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DUPLICATE_DATA Then
   sData = gSASc.SASDGetValue(rcode, RET_MSG)
   sDataThai = gSASc.SASDGetValue(rcode, RET_MSG_TH)
   Call GetResMsg(0, GetMsg(edit_Data_Fail, vbNewLine & sDataThai), sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
ElseIf val(sData) = RET_INVALID_PRECONDITION Then
   sData = gSASc.SASDGetValue(rcode, RET_MSG)
   sDataThai = gSASc.SASDGetValue(rcode, RET_MSG_TH)
   Call GetResMsg(0, GetMsg(edit_Data_Fail, vbNewLine & sDataThai), sData, vbCritical, MSG_TITLE_CRITICAL)
   mLock.UnlockUI
   mskDateFrom.SetFocus
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_EDIT_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

Update_ToDB = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Update_ToDB")
   err.Raise gErrhandler.LastErrNo, "Update_ToDB", gErrhandler.LastErrMsg
End Function

