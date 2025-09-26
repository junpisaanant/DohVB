VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS823 
   Appearance      =   0  'Flat
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "ข้อมูลเครื่องจักรที่มีอายุใช้งานเกินอายุมาตรฐานที่กำหนด"
   ClientHeight    =   7020
   ClientLeft      =   90
   ClientTop       =   1290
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
      TabIndex        =   12
      Top             =   6615
      Width           =   11445
      Begin VB.CommandButton cmdDelete 
         Caption         =   "ลบ"
         Height          =   375
         Left            =   2880
         TabIndex        =   30
         Top             =   45
         Visible         =   0   'False
         Width           =   1335
      End
      Begin VB.CommandButton cmdPrint 
         Caption         =   "พิมพ์"
         Height          =   375
         Left            =   7110
         TabIndex        =   15
         TabStop         =   0   'False
         Top             =   45
         Visible         =   0   'False
         Width           =   1335
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   375
         Left            =   4380
         TabIndex        =   14
         TabStop         =   0   'False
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
         TabIndex        =   8
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdEdit 
         Caption         =   "แก้ไข"
         Height          =   375
         Left            =   45
         TabIndex        =   7
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdAdd 
         Caption         =   "เพิ่ม"
         Height          =   375
         Left            =   0
         TabIndex        =   13
         Top             =   45
         Visible         =   0   'False
         Width           =   1335
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "ออก"
         Height          =   375
         Left            =   10080
         TabIndex        =   9
         Top             =   45
         Width           =   1335
      End
   End
   Begin VB.Frame fraMain 
      BackColor       =   &H00FFFFFF&
      Height          =   6585
      Left            =   45
      TabIndex        =   11
      Top             =   0
      Width           =   11550
      Begin VB.Frame fraDetail 
         BackColor       =   &H00D1F1F0&
         Height          =   2220
         Left            =   180
         TabIndex        =   16
         Top             =   4230
         Width           =   11220
         Begin EMS.SmartTextBox TxtIndex 
            Height          =   315
            Left            =   1590
            TabIndex        =   17
            TabStop         =   0   'False
            Top             =   255
            Width           =   780
            _ExtentX        =   1376
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox TxtMachine 
            Height          =   315
            Left            =   1590
            TabIndex        =   1
            Top             =   975
            Width           =   5100
            _ExtentX        =   8996
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   100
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
         Begin EMS.SmartTextBox TxtMaintance 
            Height          =   315
            Left            =   1590
            TabIndex        =   5
            Top             =   1695
            Width           =   4470
            _ExtentX        =   7885
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   100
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
         Begin EMS.SmartTextBox TxtPer_From 
            Height          =   315
            Left            =   1590
            TabIndex        =   2
            Top             =   1335
            Width           =   510
            _ExtentX        =   900
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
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
         Begin EMS.SmartTextBox TxtPer_To 
            Height          =   315
            Left            =   3975
            TabIndex        =   3
            Top             =   1335
            Width           =   510
            _ExtentX        =   900
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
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
         Begin EMS.SmartTextBox TxtLevel 
            Height          =   315
            Left            =   7260
            TabIndex        =   6
            Top             =   1695
            Width           =   3870
            _ExtentX        =   6826
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   100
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
         Begin EMS.SmartTextBox TxtAverage 
            Height          =   315
            Left            =   6180
            TabIndex        =   4
            Top             =   1335
            Width           =   510
            _ExtentX        =   900
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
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
         Begin EMS.SmartTextBox TxtIndex_Desc 
            Height          =   315
            Left            =   1590
            TabIndex        =   28
            TabStop         =   0   'False
            Top             =   615
            Width           =   2895
            _ExtentX        =   5106
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   20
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
            BackStyle       =   0  'Transparent
            Caption         =   "ดัชนีสภาพโดยย่อ "
            ForeColor       =   &H00C00000&
            Height          =   330
            Index           =   10
            Left            =   270
            TabIndex        =   29
            Top             =   660
            Width           =   1320
         End
         Begin VB.Label Label1 
            BackStyle       =   0  'Transparent
            Caption         =   "%  "
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   9
            Left            =   6765
            TabIndex        =   27
            Top             =   1380
            Width           =   285
         End
         Begin VB.Label Label1 
            BackStyle       =   0  'Transparent
            Caption         =   "%  "
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   8
            Left            =   4515
            TabIndex        =   26
            Top             =   1380
            Width           =   285
         End
         Begin VB.Label Label1 
            BackStyle       =   0  'Transparent
            Caption         =   "ระดับการซ่อม "
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   7
            Left            =   6210
            TabIndex        =   25
            Top             =   1740
            Width           =   2670
         End
         Begin VB.Label Label1 
            BackStyle       =   0  'Transparent
            Caption         =   "%  "
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   6
            Left            =   2130
            TabIndex        =   24
            Top             =   1380
            Width           =   285
         End
         Begin VB.Label Label1 
            BackStyle       =   0  'Transparent
            Caption         =   "ประสิทธิภาพเฉลี่ย            "
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   5
            Left            =   4845
            TabIndex        =   23
            Top             =   1380
            Width           =   1680
         End
         Begin VB.Label Label1 
            BackStyle       =   0  'Transparent
            Caption         =   "ช่วงประสิทธิภาพถึง            "
            ForeColor       =   &H00C00000&
            Height          =   330
            Index           =   4
            Left            =   2550
            TabIndex        =   22
            Top             =   1380
            Width           =   1680
         End
         Begin VB.Label Label1 
            BackStyle       =   0  'Transparent
            Caption         =   "ช่วงประสิทธิภาพจาก            "
            ForeColor       =   &H00C00000&
            Height          =   330
            Index           =   3
            Left            =   90
            TabIndex        =   21
            Top             =   1380
            Width           =   1680
         End
         Begin VB.Label Label1 
            BackStyle       =   0  'Transparent
            Caption         =   "ดัชนี "
            ForeColor       =   &H00C00000&
            Height          =   330
            Index           =   0
            Left            =   1125
            TabIndex        =   20
            Top             =   300
            Width           =   600
         End
         Begin VB.Label Label1 
            BackStyle       =   0  'Transparent
            Caption         =   "สภาพเครื่องจักรกล          "
            ForeColor       =   &H00C00000&
            Height          =   330
            Index           =   1
            Left            =   180
            TabIndex        =   19
            Top             =   1020
            Width           =   1590
         End
         Begin VB.Label Label1 
            BackStyle       =   0  'Transparent
            Caption         =   "การซ่อมบำรุง "
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   2
            Left            =   540
            TabIndex        =   18
            Top             =   1740
            Width           =   2670
         End
      End
      Begin GridEX20.GridEX grdEX 
         Height          =   3975
         Left            =   180
         TabIndex        =   0
         Top             =   180
         Width           =   11220
         _ExtentX        =   19791
         _ExtentY        =   7011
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
         FormatStyle(1)  =   "frmEMSS823.frx":0000
         FormatStyle(2)  =   "frmEMSS823.frx":015C
         FormatStyle(3)  =   "frmEMSS823.frx":020C
         FormatStyle(4)  =   "frmEMSS823.frx":02C0
         FormatStyle(5)  =   "frmEMSS823.frx":0398
         FormatStyle(6)  =   "frmEMSS823.frx":0450
         ImageCount      =   0
         PrinterProperties=   "frmEMSS823.frx":0530
      End
   End
End
Attribute VB_Name = "frmEMSS823"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS823"
Private Const SCREEN_ID = "EMSS823"
Private Const TITLE_NAME = "ข้อมูลหลักเกณฑ์การพิจารณาดัชนีสภาพเครื่องจักรกล"

Private Type TypeMode
   Mode As Enum_ScrMode
End Type

Private mScreenMode As TypeMode
Private mCGridEx As CGridEX
Private mCArray As CgrdArray

Private Errcode As Long

Private Const CONST_COL_COUNT = 12
Private Const CONST_INDEX_NO = 0
Private Const CONST_INDEX_DESC = 1
Private Const CONST_MACHINE = 2
Private Const CONST_PER_FROM = 3
Private Const CONST_PER_TO = 4
Private Const CONST_PER_AVERAGE = 5
Private Const CONST_MAINTANCE = 6
Private Const CONST_LEVEL = 7
Private Const CONST_USR_CRATE = 8
Private Const CONST_USR_DATE_CRATE = 9
Private Const CONST_USR_EDIT = 10
Private Const CONST_USR_DATE_EDIT = 11

Private mServiceName As String
Private mOBJECT_CODE As String

Public Property Let gOBJECT_CODE(pData As String)
      mOBJECT_CODE = pData
End Property

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   mScreenMode.Mode = Initial
   Call bSetUI(mScreenMode.Mode)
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

Private Sub FillData()
On Error GoTo ErrHandle

If mCArray.ItemCount > 0 Then
     TxtIndex.Text = mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_INDEX_NO)
     TxtIndex_Desc.Text = mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_INDEX_DESC)
     TxtMachine.Text = mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_MACHINE)
     TxtPer_From.Text = mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_PER_FROM)
     TxtPer_To.Text = mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_PER_TO)
     TxtAverage.Text = mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_PER_AVERAGE)
     TxtMaintance.Text = mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_MAINTANCE)
     TxtLevel.Text = mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_LEVEL)
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData")
   Err.Raise gErrhandler.LastErrNo, "FillData", gErrhandler.LastErrMsg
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
   TxtIndex_Desc.SetFocus
   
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


    Unload frmEMSS823
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
    If Not mLock.LockUI Then
        Exit Sub
    End If
Dim Errcode As Long
Dim mClsReport As clsReport
    
    Set mClsReport = New ClsRptEMSF823
'************** load form preview *******************
    Load frmPreview
    Set mClsReport.CGridArray = mCArray
    Set mClsReport.VSPrinter = frmPreview.mSVSP
'************* Preview Report *********************
   If Not mClsReport.Previews(Errcode) Then GoTo BEFORE_EXIT
'************** Show Report ************************
   Call Openform_Child(frmPreview, frmMain.hWnd, True)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrint_Click")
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
   Dim sIndexID As String
   
   
   If mScreenMode.Mode = Add Then
      blnAdd = True
   Else
      blnAdd = False
      sIndexID = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_INDEX_NO))
   End If
   
   If Not ValidateData Then GoTo BEFORE_EXIT
   If blnAdd Then
   Else
      If Not Update_ToDB Then GoTo BEFORE_EXIT
   End If
   If Not LoadData(Errcode) Then Call SET_ENABLE_UI(False, cmdExit.Name):    GoTo BEFORE_EXIT
   mScreenMode.Mode = Initial
   Call bSetUI(mScreenMode.Mode)
   Call Set_Focus_Grid(blnAdd, sIndexID)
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

Private Function Update_ToDB() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim pData(CONST_COL_COUNT - 1) As String
Dim sData As String, sDataThai As String

Update_ToDB = False

pData(CONST_INDEX_NO) = Trim$(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_INDEX_NO))
pData(CONST_INDEX_DESC) = Trim$(TxtIndex_Desc.Text)
pData(CONST_MACHINE) = Trim$(TxtMachine.Text)
pData(CONST_PER_FROM) = val(TxtPer_From.Text)
pData(CONST_PER_TO) = val(TxtPer_To.Text)
pData(CONST_PER_AVERAGE) = val(TxtAverage.Text)
pData(CONST_MAINTANCE) = Trim$(TxtMaintance.Text)
pData(CONST_LEVEL) = Trim$(TxtLevel.Text)

pSASD = gSaSc.SASDAlloc

If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "EQ_IND_ID", pData(CONST_INDEX_NO)) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "EQ_IND_ABBR", pData(CONST_INDEX_DESC)) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "EQ_IND_DESC", pData(CONST_MACHINE)) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "EFFICIENCY_FROM", pData(CONST_PER_FROM)) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "EFFICIENCY_TO", pData(CONST_PER_TO)) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "EFFICIENCY_AVG", pData(CONST_PER_AVERAGE)) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "REPAIR_DESC", pData(CONST_MAINTANCE)) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "REPAIR_LEVEL", pData(CONST_LEVEL)) Then GoTo BEFORE_EXIT
'If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT

mServiceName = "E8_UpdEquipIndicator"
'rcode = gSASc.CallService(mServiceName, pSASD, CALL_SERVICE_TIMEOUT_TRANSECTION)
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT

If rcode <= 0 Then
   Call GetResMsg(ERR_CODE_EDIT_FAIL, , mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, "RET_CODE")

If val(sData) = RET_DUPLICATE_DATA Then
   sData = gSaSc.SASDGetValue(rcode, RET_MSG)
   sDataThai = gSaSc.SASDGetValue(rcode, RET_MSG_TH)
   Call GetResMsg(0, GetMsg(edit_Data_Fail, vbNewLine & sDataThai), sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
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

Private Sub Set_Focus_Grid(ByVal blnAdd As Boolean, ByVal sData As String)
On Error GoTo ErrHandle
Dim lngResult As Long

If blnAdd Then   ' Case   Add

   If grdEX.ItemCount > 0 Then
      grdEX.Row = grdEX.ItemCount
   End If
   
Else     'Case Update
   lngResult = mCArray.FindItem(CONST_INDEX_NO, sData)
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
    If Not frmEMSS823 Is Nothing Then Set frmEMSS823 = Nothing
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
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   mScreenMode.Mode = Initial
   Call SET_UI
   '!!! Must Call ControlPermission Before InitForm_Stype !!!
   Call ControlPermission
   Call InitForm_Style(Me, True, True, True)
   Call InitGrid
   Call bSetUI(mScreenMode.Mode)
   If Not LoadData(Errcode) Then Call SET_ENABLE_UI(False, cmdExit.Name):    GoTo BEFORE_EXIT
   Call FillData
   Call Chk_Enable_Cmd
   fraDetail.BackColor = COLOR_TAB_PANEL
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
   cmdPrint.tag = gE8_CMD_PRINT
   cmdEdit.tag = gE8_CMD_EDIT
   cmdDelete.tag = gE8_CMD_DELETE
'   Call SetTagPermission(Me, mOBJECT_CODE, True)
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ControlPermission")
   Err.Raise gErrhandler.LastErrNo, "ControlPermission", gErrhandler.LastErrMsg
End Function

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

Private Sub Chk_Enable_Cmd()
On Error GoTo ErrHandle

If grdEX.ItemCount > 0 Then
   cmdEdit.enabled = cBoolTag(cmdEdit.tag)  'True
   cmdDelete.enabled = cBoolTag(cmdDelete.tag)    'True
   cmdPrint.enabled = cBoolTag(cmdPrint.tag)   'True
Else
   cmdEdit.enabled = False
   cmdDelete.enabled = False
   cmdPrint.enabled = False
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Chk_Enable_Cmd")
   Err.Raise gErrhandler.LastErrNo, "Chk_Enable_Cmd", gErrhandler.LastErrMsg
End Sub


Private Sub SET_UI()
On Error GoTo ErrHandle

fraMain.Left = 100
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

Call Grid_Init_Default(grdEX, False, True, True)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ดัชนี", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ดัชนีสภาพโดยย่อ", 5, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สภาพเครื่องจักรกล", 8, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ช่วงประสิทธิภาพจาก(%)", 5, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ช่วงประสิทธิภาพถึง(%)", 4, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประสิทธิภาพเฉลี่ย(%)", 4, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "การซ่อมบำรุง", 5, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ระดับการซ่อม", 5, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้สร้าง", 4, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่สร้าง", 4, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้แก้ไข", 4, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่แก้ไข", 4, jgexAlignCenter)

m_TotalWidth = 28
Call CrateGrid(grdEX, m_GXColumns, m_TotalWidth)

Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray
Call mCArray.init(12)
Call mCGridEx.InitObject(grdEX, mCArray, , False)

mCGridEx.ColumnFormat(CONST_INDEX_NO + 1) = cfNumeric
mCGridEx.ColumnFormat(CONST_INDEX_DESC + 1) = cfNone
mCGridEx.ColumnFormat(CONST_MACHINE + 1) = cfNone
mCGridEx.ColumnFormat(CONST_PER_FROM + 1) = cfNumeric
mCGridEx.ColumnFormat(CONST_PER_TO + 1) = cfNumeric
mCGridEx.ColumnFormat(CONST_PER_AVERAGE + 1) = cfNumeric
mCGridEx.ColumnFormat(CONST_MAINTANCE + 1) = cfNone
mCGridEx.ColumnFormat(CONST_LEVEL + 1) = cfNone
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

Private Function LoadData(ByRef Errcode As Long) As Boolean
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

mServiceName = "E8_LstEquipIndicator"
'rcode = gSASc.CallService(mServiceName, pSASD, CALL_SERVICE_TIMEOUT)
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT

If rcode <= 0 Then
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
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
   pData(CONST_INDEX_NO) = SASDGetValue_Array(gSaSc, rcode, "EQ_IND_ID", i)
   pData(CONST_INDEX_DESC) = SASDGetValue_Array(gSaSc, rcode, "EQ_IND_ABBR", i)
   pData(CONST_MACHINE) = SASDGetValue_Array(gSaSc, rcode, "EQ_IND_DESC", i)
   pData(CONST_PER_FROM) = val(SASDGetValue_Array(gSaSc, rcode, "EFFICIENCY_FROM", i))
   pData(CONST_PER_TO) = val(SASDGetValue_Array(gSaSc, rcode, "EFFICIENCY_TO", i))
   pData(CONST_PER_AVERAGE) = val(SASDGetValue_Array(gSaSc, rcode, "EFFICIENCY_AVG", i))
   pData(CONST_MAINTANCE) = SASDGetValue_Array(gSaSc, rcode, "REPAIR_DESC", i)
   pData(CONST_LEVEL) = SASDGetValue_Array(gSaSc, rcode, "REPAIR_LEVEL", i)
   pData(CONST_USR_CRATE) = SASDGetValue_Array(gSaSc, rcode, "CREATE_USER", i)
   pData(CONST_USR_DATE_CRATE) = SASDGetValue_Array(gSaSc, rcode, "CREATE_DATETIME", i)
   pData(CONST_USR_EDIT) = SASDGetValue_Array(gSaSc, rcode, "UPDATE_USER", i)
   pData(CONST_USR_DATE_EDIT) = SASDGetValue_Array(gSaSc, rcode, "UPDATE_DATETIME", i)
   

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

Private Function bSetUI(enScrMode As Enum_ScrMode) As Boolean
On Error GoTo ErrHandle
Dim UI As control

   Select Case enScrMode
      Case Enum_ScrMode.Initial
         
         cmdPrint.Visible = True
         cmdAdd.Visible = False
         cmdAdd.enabled = False
         cmdEdit.enabled = cBoolTag(cmdEdit.tag)   'True
         cmdEdit.Visible = True
         cmdSearch.Visible = False
         cmdSave.Visible = False
         cmdCancel.Visible = False
         cmdExit.Visible = True
         grdEX.enabled = True
         For Each UI In Controls
            If TypeOf UI Is SmartTextBox Then
               UI.Locked = True
               UI.TabStop = False
            End If
         Next
         
      Case Enum_ScrMode.Edit
         
         cmdPrint.Visible = False
         cmdPrint.enabled = False
         cmdAdd.Visible = False
         cmdEdit.enabled = False
         cmdDelete.Visible = False
         cmdSearch.Visible = False
         cmdSave.Visible = True
         cmdCancel.Visible = True
         cmdExit.Visible = False
         grdEX.enabled = False
         For Each UI In Controls
            If TypeOf UI Is SmartTextBox Then
               If UI.Name = "TxtIndex" Then
                  UI.Locked = True
                  UI.TabStop = False
               Else
                  UI.Locked = False
                  UI.TabStop = True
               End If
            End If
         Next
         
   End Select
   'cmdPrint.Visible = True 'edit by surachai 19/4/2004 ยังไม่ได้ใส่event ให้
   'cmdPrint.Enabled = True 'edit by surachai 19/4/2004 ยังไม่ได้ใส่event ให้
   
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "bSetUI")
   Err.Raise gErrhandler.LastErrNo, "bSetUI", gErrhandler.LastErrMsg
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

Private Sub TxtAverage_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(TxtAverage)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "TxtAverage_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "TxtAverage_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub TxtIndex_Desc_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(TxtIndex_Desc)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "TxtIndex_Desc_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "TxtIndex_Desc_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub TxtLevel_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(TxtLevel)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "TxtLevel_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "TxtLevel_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub TxtMachine_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(TxtMachine)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "TxtMachine_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "TxtMachine_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub TxtMaintance_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(TxtMaintance)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "TxtMaintance_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "TxtMaintance_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub TxtPer_From_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(TxtPer_From)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "TxtPer_From_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "TxtPer_From_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub TxtPer_From_LostFocus()
On Error GoTo ErrHandle

TxtAverage.Text = Calculate_Average(val(TxtPer_From.Text), val(TxtPer_To.Text))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "TxtPer_From_LostFocus")
   Err.Raise gErrhandler.LastErrNo, "TxtPer_From_LostFocus", gErrhandler.LastErrMsg
End Sub

Private Sub TxtPer_To_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(TxtPer_To)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "TxtPer_To_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "TxtPer_To_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim lngResult As Long
ValidateData = False

   If Trim$(TxtIndex_Desc.Text) = "" Then
      MsgBox "กรุณากรอกข้อมูลดัชนีสภาพโดยย่อ", vbExclamation
      mLock.UnlockUI
      TxtIndex_Desc.SetFocus
      GoTo BEFORE_EXIT
   Else
      lngResult = mCArray.FindItem(CONST_INDEX_DESC, Trim$(TxtIndex_Desc.Text))
         If lngResult > 0 Then
            If mScreenMode.Mode = Edit Then
               If lngResult = grdEX.Row Then
                  GoTo STEP1
               End If
            End If
            Call GetResMsg(0, GetMsg(Duplicate_Data, "ดัชนีสภาพโดยย่อ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            TxtIndex_Desc.SetFocus
            GoTo BEFORE_EXIT
         End If
   End If
   
STEP1:

   If Trim$(TxtMachine.Text) = "" Then
      MsgBox "กรุณากรอกข้อมูลสภาพเครื่องจักร", vbExclamation
      mLock.UnlockUI
      TxtMachine.SetFocus
      GoTo BEFORE_EXIT
   Else
      lngResult = mCArray.FindItem(CONST_MACHINE, Trim$(TxtMachine.Text))
         If lngResult > 0 Then
            If mScreenMode.Mode = Edit Then
               If lngResult = grdEX.Row Then
                  GoTo STEP2
               End If
            End If
            Call GetResMsg(0, GetMsg(Duplicate_Data, "สภาพเครื่องจักร"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            TxtMachine.SetFocus
            GoTo BEFORE_EXIT
         End If
   End If

STEP2:

   If Trim$(TxtPer_From.Text) = "" Then
      MsgBox "กรุณากรอกข้อมูลช่วงประสิทธิภาพจาก", vbExclamation
      mLock.UnlockUI
      TxtPer_From.SetFocus
      GoTo BEFORE_EXIT
   Else
      If Not IsNumeric(TxtPer_From.Text) Then
         MsgBox "ข้อมูลช่วงประสิทธิภาพจากไม่ถูกต้อง [%]", vbExclamation
         mLock.UnlockUI
         TxtPer_From.SetFocus
         GoTo BEFORE_EXIT
      Else
         If val(TxtPer_From.Text) > 100 Then
            MsgBox "ข้อมูลช่วงประสิทธิภาพจากไม่ถูกต้อง [%]", vbExclamation
            mLock.UnlockUI
            TxtPer_From.SetFocus
            GoTo BEFORE_EXIT
         End If
         'If Not CheckPercent(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_INDEX_NO), _
         '                    Trim$(TxtPer_From.Text), grdEX.RowIndex(grdEX.Row), CONST_PER_FROM, "ช่วงประสิทธิภาพจาก") Then
         '      GoTo BEFORE_EXIT
         'End If
      End If
   End If

   If Trim$(TxtPer_To.Text) = "" Then
      MsgBox "กรุณากรอกข้อมูลช่วงประสิทธิภาพถึง", vbExclamation
      mLock.UnlockUI
      TxtPer_To.SetFocus
      GoTo BEFORE_EXIT
   Else
      If Not IsNumeric(TxtPer_To.Text) Then
         MsgBox "ช่วงประสิทธิภาพถึงไม่ถูกต้อง [%]", vbExclamation
         mLock.UnlockUI
         TxtPer_To.SetFocus
         GoTo BEFORE_EXIT
      Else
         If val(TxtPer_To.Text) > 100 Then
            MsgBox "ช่วงประสิทธิภาพถึงไม่ถูกต้อง [%]", vbExclamation
            mLock.UnlockUI
            TxtPer_To.SetFocus
            GoTo BEFORE_EXIT
         End If
         'If Not CheckPercent(mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_INDEX_NO), _
         '                    Trim$(TxtPer_To.Text), grdEX.RowIndex(grdEX.Row), CONST_PER_TO, "ช่วงประสิทธิภาพถึง") Then
         '      GoTo BEFORE_EXIT
         'End If
      End If
   End If
   
   If val(TxtPer_From.Text) > val(TxtPer_To.Text) Then
      MsgBox "ช่วงประสิทธิภาพจากมากกว่าช่วงประสิทธิภาพถึง", vbExclamation
      mLock.UnlockUI
      TxtPer_From.SetFocus
      GoTo BEFORE_EXIT
   Else
      If Not CheckPercent Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   
   If Trim$(TxtAverage.Text) = "" Then
      TxtAverage.Text = Calculate_Average(val(TxtPer_From.Text), val(TxtPer_To.Text))
   Else
      If Not IsNumeric(TxtAverage.Text) Then
         MsgBox "ข้อมูลประสิทธิภาพเฉลี่ยไม่ถูกต้อง [%]", vbExclamation
         mLock.UnlockUI
         TxtAverage.SetFocus
         GoTo BEFORE_EXIT
      Else
         If val(TxtAverage.Text) > 100 Then
            MsgBox "ข้อมูลประสิทธิภาพเฉลี่ยไม่ถูกต้อง [%]", vbExclamation
            mLock.UnlockUI
            TxtAverage.SetFocus
            GoTo BEFORE_EXIT
         End If
         If (val(TxtAverage.Text) < val(TxtPer_From.Text)) Or (val(TxtAverage.Text) > val(TxtPer_To.Text)) Then
            MsgBox "ข้อมูลประสิทธิภาพเฉลี่ยไม่อยู่ในช่วง [%]", vbExclamation
            mLock.UnlockUI
            TxtAverage.SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
   End If

ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function CheckPercent() As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim lngRow As Long
Dim dblPercent_From As Double
Dim dblPercent_To As Double
Dim sCaptionFrom As String, sCaptionTo As String

dblPercent_From = val(TxtPer_From.Text)
dblPercent_To = val(TxtPer_To.Text)
sCaptionFrom = "ช่วงประสิทธิภาพจาก"
sCaptionTo = "ช่วงประสิทธิภาพถึง"
lngRow = grdEX.RowIndex(grdEX.Row)

CheckPercent = False

If lngRow = mCArray.ItemCount Then  ' อยู่ตำแหน่งสุดท้าย

   For i = mCArray.ItemCount To 1 Step -1   ' Check Percent จาก มาก => น้อย
      If i <> lngRow Then ' ไม่ใช้ตำแหน่งที่อยู่
            If dblPercent_From >= val(mCArray.data(i, CONST_PER_FROM)) Or dblPercent_From >= val(mCArray.data(i, CONST_PER_TO)) Then
               Call MsgBox("ข้อมูล" & sCaptionFrom & "ไม่ถูกต้อง[%] เนื่องจาก" & vbNewLine & "มีค่ามากกว่าหรือเท่ากับ ดัชนี " & mCArray.data(i, CONST_INDEX_NO), vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               TxtPer_From.SetFocus
               GoTo BEFORE_EXIT
            End If
            
            If dblPercent_To >= val(mCArray.data(i, CONST_PER_FROM)) Or dblPercent_To >= val(mCArray.data(i, CONST_PER_TO)) Then
               Call MsgBox("ข้อมูล" & sCaptionTo & "ไม่ถูกต้อง[%] เนื่องจาก" & vbNewLine & "มีค่ามากกว่าหรือเท่ากับ ดัชนี " & mCArray.data(i, CONST_INDEX_NO), vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               TxtPer_To.SetFocus
               GoTo BEFORE_EXIT
            End If
      End If
   Next

ElseIf lngRow = 1 Then ' อยู่ตำแหน่งแรก

   For i = 1 To mCArray.ItemCount   ' Check Percent จาก น้อย => มาก
      If i <> lngRow Then ' ไม่ใช้ตำแหน่งที่อยู่
            If dblPercent_From <= val(mCArray.data(i, CONST_PER_TO)) Or dblPercent_From <= val(mCArray.data(i, CONST_PER_FROM)) Then
               Call MsgBox("ข้อมูล" & sCaptionFrom & "ไม่ถูกต้อง[%] เนื่องจาก" & vbNewLine & "มีค่าน้อยกว่าหรือเท่ากับ ดัชนี " & mCArray.data(i, CONST_INDEX_NO), vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               TxtPer_From.SetFocus
               GoTo BEFORE_EXIT
            End If
            
            If dblPercent_To <= val(mCArray.data(i, CONST_PER_TO)) Or dblPercent_To <= val(mCArray.data(i, CONST_PER_FROM)) Then
               Call MsgBox("ข้อมูล" & sCaptionTo & "ไม่ถูกต้อง[%] เนื่องจาก" & vbNewLine & "มีค่าน้อยกว่าหรือเท่ากับ ดัชนี " & mCArray.data(i, CONST_INDEX_NO), vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               TxtPer_To.SetFocus
               GoTo BEFORE_EXIT
            End If
      End If
   Next

Else  ' ไม่ใช่ตำแหน่งแรกและตำแหน่งสุดท้าย

   For i = mCArray.ItemCount To lngRow Step -1   ' Check Percent จาก น้อย => มาก ถึง row นั้นๆ
      If i <> lngRow Then ' ไม่ใช้ตำแหน่งที่อยู่
            If dblPercent_From <= val(mCArray.data(i, CONST_PER_FROM)) Or dblPercent_From <= val(mCArray.data(i, CONST_PER_TO)) Then
               Call MsgBox("ข้อมูล" & sCaptionFrom & "ไม่ถูกต้อง[%] เนื่องจาก" & vbNewLine & "มีค่าน้อยกว่าหรือเท่ากับ ดัชนี " & mCArray.data(i, CONST_INDEX_NO), vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               TxtPer_From.SetFocus
               GoTo BEFORE_EXIT
            End If
            
            If dblPercent_To <= val(mCArray.data(i, CONST_PER_FROM)) Or dblPercent_To <= val(mCArray.data(i, CONST_PER_TO)) Then
               Call MsgBox("ข้อมูล" & sCaptionTo & "ไม่ถูกต้อง[%] เนื่องจาก" & vbNewLine & "มีค่าน้อยกว่าหรือเท่ากับ ดัชนี " & mCArray.data(i, CONST_INDEX_NO), vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               TxtPer_To.SetFocus
               GoTo BEFORE_EXIT
            End If
      End If
   Next


   For i = 1 To lngRow   ' Check Percent จาก มาก => น้อย ถึง row นั้นๆ
      If i <> lngRow Then ' ไม่ใช้ตำแหน่งที่อยู่
            If dblPercent_From >= val(mCArray.data(i, CONST_PER_FROM)) Or dblPercent_From >= val(mCArray.data(i, CONST_PER_TO)) Then
               Call MsgBox("ข้อมูล" & sCaptionFrom & "ไม่ถูกต้อง[%] เนื่องจาก" & vbNewLine & "มีค่ามากกว่าหรือเท่ากับ ดัชนี " & mCArray.data(i, CONST_INDEX_NO), vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               TxtPer_From.SetFocus
               GoTo BEFORE_EXIT
            End If
            
            If dblPercent_To >= val(mCArray.data(i, CONST_PER_FROM)) Or dblPercent_To >= val(mCArray.data(i, CONST_PER_TO)) Then
               Call MsgBox("ข้อมูล" & sCaptionTo & "ไม่ถูกต้อง[%] เนื่องจาก" & vbNewLine & "มีค่ามากกว่าหรือเท่ากับ ดัชนี " & mCArray.data(i, CONST_INDEX_NO), vbExclamation, MSG_TITLE_EXCLAMATION)
               mLock.UnlockUI
               TxtPer_To.SetFocus
               GoTo BEFORE_EXIT
            End If
      End If
   Next

End If

CheckPercent = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckPercent")
   Err.Raise gErrhandler.LastErrNo, "CheckPercent", gErrhandler.LastErrMsg
End Function

Private Function Calculate_Average(ByVal dblPerFrom As Double, ByVal dblPerTo As Double) As Double
On Error GoTo ErrHandle

Calculate_Average = Format$((dblPerFrom + dblPerTo) / 2, "##0")

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Calculate_Average")
   Err.Raise gErrhandler.LastErrNo, "Calculate_Average", gErrhandler.LastErrMsg
End Function

Private Sub TxtPer_To_LostFocus()
On Error GoTo ErrHandle

TxtAverage.Text = Calculate_Average(val(TxtPer_From.Text), val(TxtPer_To.Text))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "TxtPer_To_LostFocus")
   Err.Raise gErrhandler.LastErrNo, "TxtPer_To_LostFocus", gErrhandler.LastErrMsg
End Sub
