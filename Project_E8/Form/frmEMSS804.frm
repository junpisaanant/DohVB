VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS804 
   Appearance      =   0  'Flat
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "ข้อมูลเครื่องจักรที่มีอายุใช้งานเกินอายุมาตรฐานที่กำหนด"
   ClientHeight    =   7020
   ClientLeft      =   -15
   ClientTop       =   1560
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
      TabIndex        =   14
      Top             =   6615
      Width           =   11445
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   375
         Left            =   4380
         TabIndex        =   8
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ยกเลิก"
         Height          =   375
         Left            =   10080
         TabIndex        =   10
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdSave 
         Caption         =   "บันทึก"
         Height          =   375
         Left            =   8640
         TabIndex        =   9
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "ลบ"
         Height          =   375
         Left            =   2880
         TabIndex        =   7
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdEdit 
         Caption         =   "แก้ไข"
         Height          =   375
         Left            =   1440
         TabIndex        =   6
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdAdd 
         Caption         =   "เพิ่ม"
         Height          =   375
         Left            =   0
         TabIndex        =   5
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "ออก"
         Height          =   375
         Left            =   10080
         TabIndex        =   11
         Top             =   45
         Width           =   1335
      End
   End
   Begin VB.Frame FraMain 
      BackColor       =   &H00FFFFFF&
      Height          =   6630
      Left            =   90
      TabIndex        =   12
      Top             =   -45
      Width           =   11550
      Begin VB.Frame Frame2 
         BackColor       =   &H00D1F1F0&
         Height          =   1770
         Left            =   135
         TabIndex        =   15
         Top             =   4770
         Width           =   11265
         Begin EMS.SmartTextBox txtYear 
            Height          =   315
            Left            =   4680
            TabIndex        =   1
            Top             =   180
            Width           =   690
            _ExtentX        =   1217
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
         Begin EMS.SmartTextBox txtNonGov 
            Height          =   315
            Left            =   4680
            TabIndex        =   2
            Top             =   585
            Width           =   375
            _ExtentX        =   661
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   3
            MaxValue        =   0
            MaxLength       =   3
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
         Begin EMS.SmartTextBox txtMark 
            Height          =   315
            Left            =   4680
            TabIndex        =   4
            Top             =   1305
            Width           =   4470
            _ExtentX        =   7885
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
         Begin EMS.SmartTextBox txtGov 
            Height          =   315
            Left            =   4680
            TabIndex        =   3
            Top             =   945
            Width           =   375
            _ExtentX        =   661
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   3
            MaxValue        =   0
            MaxLength       =   3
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
         Begin VB.Label Label4 
            BackColor       =   &H00D1F1F0&
            Caption         =   "เท่า (เครื่องจักรฯ นอกเงินทุน)  ของอายุการใช้งานมาตรฐาน"
            Height          =   285
            Left            =   5130
            TabIndex        =   20
            Top             =   990
            Width           =   4110
         End
         Begin VB.Label Label2 
            BackColor       =   &H00D1F1F0&
            Caption         =   "เท่า(เครื่องจักรฯ ในเงินทุน)   ของอายุการใช้งานมาตรฐาน "
            Height          =   285
            Left            =   5130
            TabIndex        =   19
            Top             =   630
            Width           =   4110
         End
         Begin VB.Label Label1 
            BackStyle       =   0  'Transparent
            Caption         =   "ประจำปีงบประมาณ "
            ForeColor       =   &H00C00000&
            Height          =   330
            Index           =   0
            Left            =   3270
            TabIndex        =   18
            Top             =   225
            Width           =   1365
         End
         Begin VB.Label Label1 
            BackStyle       =   0  'Transparent
            Caption         =   "อายุใช้งานเกิน            "
            ForeColor       =   &H00C00000&
            Height          =   330
            Index           =   1
            Left            =   3540
            TabIndex        =   17
            Top             =   630
            Width           =   5820
         End
         Begin VB.Label Label1 
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเหตุ "
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   2
            Left            =   3870
            TabIndex        =   16
            Top             =   1350
            Width           =   2670
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   4515
         Left            =   90
         TabIndex        =   13
         Top             =   135
         Width           =   11310
         Begin GridEX20.GridEX GrdEX 
            Height          =   4470
            Left            =   45
            TabIndex        =   0
            Top             =   45
            Width           =   11265
            _ExtentX        =   19870
            _ExtentY        =   7885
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
            FormatStyle(1)  =   "frmEMSS804.frx":0000
            FormatStyle(2)  =   "frmEMSS804.frx":015C
            FormatStyle(3)  =   "frmEMSS804.frx":020C
            FormatStyle(4)  =   "frmEMSS804.frx":02C0
            FormatStyle(5)  =   "frmEMSS804.frx":0398
            FormatStyle(6)  =   "frmEMSS804.frx":0450
            ImageCount      =   0
            PrinterProperties=   "frmEMSS804.frx":0530
         End
         Begin VB.Shape Shape1 
            BackColor       =   &H00E0E0E0&
            BackStyle       =   1  'Opaque
            BorderColor     =   &H00000000&
            BorderStyle     =   0  'Transparent
            FillColor       =   &H00FFFFFF&
            FillStyle       =   0  'Solid
            Height          =   4290
            Left            =   0
            Top             =   0
            Width           =   11310
         End
      End
   End
End
Attribute VB_Name = "frmEMSS804"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS804"
Private Const SCREEN_ID = "EMSS804"
Private Const TITLE_NAME = "กำหนดจำนวนเท่าของอายุใช้งานมาตรฐาน"

Private errcode As Long

Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Private Const CONST_COL_COUNT = 10
Private Const CONST_NO = 0
Private Const CONST_YEAR = 1
Private Const CONST_AGE_NON_GOVERNMENT = 2
Private Const CONST_AGE_GOVERNMENT = 3
Private Const CONST_MARK = 4
Private Const CONST_USR_CRATE = 5
Private Const CONST_USR_DATE_CRATE = 6
Private Const CONST_USR_EDIT = 7
Private Const CONST_USR_DATE_EDIT = 8
Private Const CONST_CHK_USED = 9


Private Type TypeMode
   Mode As Enum_ScrMode
End Type

Private mScreenMode As TypeMode
Private mOBJECT_CODE As String

Public Property Let gOBJECT_CODE(pData As String)
      mOBJECT_CODE = pData
End Property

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
   If grdEX.enabled Then grdEX.SetFocus
   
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

If grdEX.Row > 0 Then
   If mCArray.ItemCount > 0 Then
      iRow = grdEX.Row
      If MsgBox(GetMsg(Delete_Data_Confirm, "ประจำปีงบประมาณ"), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
         If Not Delete_ToDB Then GoTo BEFORE_EXIT
         mCArray.Remove grdEX.RowIndex(grdEX.Row)
         Call ListOrderSeq
         mCGridEx.Rebind
         If grdEX.ItemCount = 0 Then
            Call bSetUI(Initial)
         Else
           grdEX.Row = iRow
         End If
         Call FillData
         Call Chk_Enable_Cmd
         mLock.UnlockUI
         If grdEX.enabled Then grdEX.SetFocus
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

Private Function Delete_ToDB() As Boolean
On Error GoTo ErrHandle

Dim pSASD As Long
Dim rcode As Long
Dim sYear  As String
Dim sMsgThai As String
Dim sData As String

Delete_ToDB = False

sYear = Trim$(txtYear.Text)

pSASD = gSaSc.SASDAlloc
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sYear) Then GoTo BEFORE_EXIT
'If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT

'rcode = gSASc.CallService("E8_DelDefineAge", pSASD, CALL_SERVICE_TIMEOUT_TRANSECTION)
If Not modUtil.CallService(gSaSc, "E8_DelDefineAge", pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT

If rcode <= 0 Then
   Call GetResMsg(ERR_CODE_DELETE_FAIL, , gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_INVALID_PRECONDITION Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   sMsgThai = gSaSc.SASDGetValue(rcode, RET_MSG_TH)
   Call GetResMsg(0, GetMsg(Delete_Data_Fail, vbNewLine & sMsgThai), sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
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
   txtNonGov.SetFocus
   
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
    Unload frmEMSS804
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
   Dim blnAdd As Boolean
   Dim sYear As String
   
   If mScreenMode.Mode = Add Then
      blnAdd = True
   Else
      blnAdd = False
      sYear = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_YEAR))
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
   Call Set_Focus_Grid(blnAdd, sYear)
   Call FillData
   Call Chk_Enable_Cmd
   mLock.UnlockUI
   If grdEX.enabled Then grdEX.SetFocus
   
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

Private Sub Set_Focus_Grid(ByVal blnAdd As Boolean, ByVal sData As String)
On Error GoTo ErrHandle
Dim lngResult As Long

If blnAdd Then   ' Case   Add

   If grdEX.ItemCount > 0 Then
      grdEX.Row = grdEX.ItemCount
   End If
   
Else     'Case Update
   lngResult = mCArray.FindItem(CONST_YEAR, sData)
   If lngResult > 0 Then
      grdEX.Row = lngResult
   End If
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Set_Focus_Grid")
   Err.Raise gErrhandler.LastErrNo, "Set_Focus_Grid", gErrhandler.LastErrMsg
End Sub

Private Function Update_ToDB() As Boolean
On Error GoTo ErrHandle

Dim pSASD As Long
Dim rcode As Long
Dim sYear  As String, sMark As String, sUsed As String
Dim sNonGov As String
Dim sGov As String
Dim sData As String

Update_ToDB = False

sYear = Trim$(txtYear.Text)
sMark = Trim$(txtMark.Text)
sNonGov = Format$(Trim$(txtNonGov.Text), "#.0")
sGov = Format$(Trim$(txtGov.Text), "#.0")
pSASD = gSaSc.SASDAlloc
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sYear) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "AGE_NON_GOVERNMENT", sNonGov) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "AGE_GOVERNMENT", sGov) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "REMARK", sMark) Then GoTo BEFORE_EXIT
'If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT

'rcode = gSASc.CallService("E8_UpdDefineAge", pSASD, CALL_SERVICE_TIMEOUT_TRANSECTION)
If Not modUtil.CallService(gSaSc, "E8_UpdDefineAge", pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT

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

Private Function Insert_ToDB() As Boolean
On Error GoTo ErrHandle

Dim pSASD As Long
Dim rcode As Long
Dim sYear  As String, sMark As String, sUsed As String
Dim sNonGov As String
Dim sGov As String
Dim sData As String

Insert_ToDB = False

sYear = Trim$(txtYear.Text)
sMark = Trim$(txtMark.Text)
sNonGov = Format$(Trim$(txtNonGov.Text), "#.0")
sGov = Format$(Trim$(txtGov.Text), "#.0")
pSASD = gSaSc.SASDAlloc
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sYear) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "AGE_NON_GOVERNMENT", sNonGov) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "AGE_GOVERNMENT", sGov) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "REMARK", sMark) Then GoTo BEFORE_EXIT
'If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'rcode = gSASc.CallService("E8_InsDefineAge", pSASD, CALL_SERVICE_TIMEOUT_TRANSECTION)
If Not modUtil.CallService(gSaSc, "E8_InsDefineAge", pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT

If rcode <= 0 Then
   Call GetResMsg(ERR_CODE_ADD_FAIL, , gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_ADD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

Insert_ToDB = True


BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Insert_ToDB")
   Err.Raise gErrhandler.LastErrNo, "Insert_ToDB", gErrhandler.LastErrMsg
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
      Else
         If mCArray.FindItem(CONST_YEAR, Trim$(txtYear.Text)) > 0 Then
            Call GetResMsg(0, GetMsg(Duplicate_Data, "ประจำปีงบประมาณ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtYear.SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
   End If
End If

If Trim$(txtNonGov.Text) = "" Then
   Call GetResMsg(ERR_CODE_DATA_NOT_NULL, "จำนวนเท่าของอายุงานมาตรฐาน" & vbNewLine & " ของเครื่องจักรในเงินทุน", , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   txtNonGov.SetFocus
   GoTo BEFORE_EXIT
Else
   If Not CheckNumberFloating(txtNonGov.Text, "9.9") Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "จำนวนเท่าของอายุงานมาตรฐาน" & vbNewLine & "ของเครื่องจักรในเงินทุน", " [ตัวเลขทศนิยม 1,1]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtNonGov.SetFocus
      GoTo BEFORE_EXIT
   End If
End If

If Trim$(txtGov.Text) = "" Then
   Call GetResMsg(ERR_CODE_DATA_NOT_NULL, "จำนวนเท่าของอายุงานมาตรฐาน" & vbNewLine & "ของเครื่องจักรนอกเงินทุนหมุนเวียน", , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   txtGov.SetFocus
   GoTo BEFORE_EXIT
Else
   If Not CheckNumberFloating(txtGov.Text, "9.9") Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "จำนวนเท่าของอายุงานมาตรฐาน" & vbNewLine & "ของเครื่องจักรนอกเงินทุนหมุนเวียน", " [ตัวเลขทศนิยม 1,1]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtGov.SetFocus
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
    Set frmEMSS804 = Nothing
    Call ShowMainMenu(True)
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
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

   Call DisableCmd_Gov
   Call bSetUI(mScreenMode.Mode)
   If Not LoadData(errcode) Then Call SET_ENABLE_UI(False, cmdExit.Name):    GoTo BEFORE_EXIT
   Call FillData
   Call Chk_Enable_Cmd
   Frame2.BackColor = COLOR_TAB_PANEL
   Label2.BackColor = COLOR_TAB_PANEL
   Label4.BackColor = COLOR_TAB_PANEL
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

Private Sub DisableCmd_Gov()
On Error GoTo ErrHandle

If gCurrBudgetEquipType = gBudgetEquipType.Gov_Code Then   'ในเงินทุน
   cmdAdd.tag = "0"
   cmdEdit.tag = "0"
   cmdDelete.tag = "0"
   cmdSearch.tag = "0"
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DisableCmd_Gov")
   Err.Raise gErrhandler.LastErrNo, "DisableCmd_Gov", gErrhandler.LastErrMsg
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

If grdEX.ItemCount > 0 Then
   If CheckFlagOrgCenter Then
      cmdEdit.enabled = cBoolTag(cmdEdit.tag)     ' True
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
     txtYear.Text = mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_YEAR)
     txtNonGov.Text = Format$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_AGE_NON_GOVERNMENT), "#.0")
     txtGov.Text = Format$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_AGE_GOVERNMENT), "#.0")
     txtMark.Text = mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_MARK)
   End If
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData")
   Err.Raise gErrhandler.LastErrNo, "FillData", gErrhandler.LastErrMsg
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
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
'If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'rcode = gSASc.CallService("E8_LstDefineAge", pSASD, CALL_SERVICE_TIMEOUT)
If Not modUtil.CallService(gSaSc, "E8_LstDefineAge", pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT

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
   pData(CONST_AGE_NON_GOVERNMENT) = Format$(val(gSaSc.SASDGetValue(rcode, "AGE_NON_GOVERNMENT" & "[" & i & "]")), "#.0")
   pData(CONST_AGE_GOVERNMENT) = Format$(val(gSaSc.SASDGetValue(rcode, "AGE_GOVERNMENT" & "[" & i & "]")), "#.0")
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

Private Sub SET_ENABLE_UI(ByVal pBlnEnabled As Boolean, Optional ByVal pNameNotEnabled As String)
On Error GoTo ErrHandle
Dim UI As Control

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

Private Sub InitGrid()

On Error GoTo ErrHandle

Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Call Grid_Init_Default(grdEX, False, True, True)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบประมาณ", 3, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ในเงินทุนหมุนเวียน", 3, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "นอกเงินทุนหมุนเวียน", 3, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุ", 5, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้สร้าง", 3, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่สร้าง", 3, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้แก้ไข", 3, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่แก้ไข", 3, jgexAlignCenter)
'Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ID", 0, jgexAlignCenter, jgexNoButton, , False)
'Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "CHECK USED", 0, jgexAlignCenter, jgexNoButton, , False)
m_TotalWidth = 19
   
Call CrateGrid(grdEX, m_GXColumns, m_TotalWidth)

Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray
Call mCArray.init(10)
Call mCGridEx.InitObject(grdEX, mCArray, , False)

mCGridEx.ColumnFormat(CONST_NO + 1) = cfNumeric
mCGridEx.ColumnFormat(CONST_YEAR + 1) = cfNone
mCGridEx.ColumnFormat(CONST_AGE_NON_GOVERNMENT + 1) = cfNumberFloat1Digit
mCGridEx.ColumnFormat(CONST_AGE_GOVERNMENT + 1) = cfNumberFloat1Digit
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
Dim UI As Control
Select Case enScrMode
   Case Enum_ScrMode.Initial
   
      cmdAdd.Visible = True
      cmdEdit.Visible = True
      cmdDelete.Visible = True
      cmdSearch.Visible = False
      If CheckFlagOrgCenter Then
         cmdAdd.enabled = cBoolTag(cmdAdd.tag)    'True
      Else
         cmdAdd.enabled = False
      End If
      If grdEX.ItemCount > 0 Then
         If CheckFlagOrgCenter Then
            cmdEdit.enabled = cBoolTag(cmdEdit.tag) 'True
            cmdDelete.enabled = cBoolTag(cmdDelete.tag)    'True
         Else
            cmdEdit.enabled = False
            cmdDelete.enabled = False
         End If
      Else
         cmdEdit.enabled = False
         cmdDelete.enabled = False
      End If

      '         cmdPrint.Visible = True
      cmdSave.Visible = False
      cmdCancel.Visible = False
      cmdExit.Visible = True
      grdEX.enabled = True
      For Each UI In Controls
         If TypeOf UI Is SmartTextBox Then
            UI.Locked = True
            UI.TabStop = False
            UI.Text = ""
            UI.tag = ""
         End If
      Next
      
   Case Enum_ScrMode.Add
   
      cmdAdd.enabled = False
      cmdEdit.Visible = False
      cmdDelete.Visible = False
      cmdSearch.Visible = False
      '         cmdPrint.Visible = False
      cmdSave.Visible = True
      cmdCancel.Visible = True
      cmdExit.Visible = False
      grdEX.enabled = False
      For Each UI In Controls
         If TypeOf UI Is SmartTextBox Then
               UI.Locked = False
               UI.TabStop = True
               UI.Text = ""
               UI.tag = ""
         End If
      Next
            
   Case Enum_ScrMode.Edit
   
      cmdAdd.Visible = False
      cmdEdit.enabled = False
      cmdDelete.Visible = False
      cmdSearch.Visible = False
      '         cmdPrint.Visible = False
      cmdSave.Visible = True
      cmdCancel.Visible = True
      cmdExit.Visible = False
      grdEX.enabled = False
      For Each UI In Controls
         If TypeOf UI Is SmartTextBox Then
            If UI.Name = txtYear.Name Then
               UI.Locked = True
               UI.TabStop = False
            Else
               UI.Locked = False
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


Private Sub txtGov_GotFocus()
On Error GoTo ErrHandle


   Call SetHighLightTextBox(txtGov)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtGov_GotFocus")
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

Private Sub txtNonGov_GotFocus()
On Error GoTo ErrHandle


   Call SetHighLightTextBox(txtNonGov)


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtNonGov_GotFocus")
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
