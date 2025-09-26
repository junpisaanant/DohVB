VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS864 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   8445
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   13320
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8445
   ScaleWidth      =   13320
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6570
      Left            =   60
      TabIndex        =   21
      Top             =   -90
      Width           =   11550
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการสืบค้น"
         Height          =   1740
         Left            =   120
         TabIndex        =   22
         Top             =   135
         Width           =   11300
         Begin VB.ComboBox cboStatus 
            Height          =   315
            ItemData        =   "frmEMSS864.frx":0000
            Left            =   6920
            List            =   "frmEMSS864.frx":000D
            TabIndex        =   17
            Text            =   "ทั้งหมด"
            Top             =   1260
            Width           =   2055
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   1
            Left            =   5425
            Picture         =   "frmEMSS864.frx":003B
            Style           =   1  'Graphical
            TabIndex        =   16
            TabStop         =   0   'False
            Top             =   1260
            Width           =   405
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   0
            Left            =   3310
            Picture         =   "frmEMSS864.frx":073B
            Style           =   1  'Graphical
            TabIndex        =   14
            TabStop         =   0   'False
            Top             =   1260
            Width           =   405
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Index           =   2
            Left            =   2835
            TabIndex        =   2
            TabStop         =   0   'False
            Top             =   525
            Width           =   375
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Index           =   3
            Left            =   2835
            TabIndex        =   8
            TabStop         =   0   'False
            Top             =   900
            Width           =   375
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   9960
            TabIndex        =   19
            Top             =   660
            Width           =   1185
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Index           =   4
            Left            =   6920
            TabIndex        =   11
            TabStop         =   0   'False
            Top             =   900
            Width           =   375
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   9960
            TabIndex        =   18
            Top             =   225
            Width           =   1185
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Index           =   0
            Left            =   6920
            TabIndex        =   5
            TabStop         =   0   'False
            Top             =   525
            Width           =   375
         End
         Begin EMS.SmartTextBox txtDescAdderss 
            Height          =   315
            Left            =   3270
            TabIndex        =   3
            TabStop         =   0   'False
            Top             =   525
            Width           =   2560
            _ExtentX        =   4524
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   0
            MaxLength       =   0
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
         Begin EMS.SmartTextBox txtTypeCodeFrom 
            Height          =   315
            Left            =   2115
            TabIndex        =   7
            Top             =   900
            Width           =   690
            _ExtentX        =   1217
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   0
            MaxLength       =   2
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
         Begin EMS.SmartTextBox txtDescMachTypeFrom 
            Height          =   315
            Left            =   3270
            TabIndex        =   9
            TabStop         =   0   'False
            Top             =   900
            Width           =   2560
            _ExtentX        =   4524
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   0
            MaxLength       =   0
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
            Left            =   2115
            TabIndex        =   0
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
         Begin EMS.SmartTextBox txtTypeCodeTo 
            Height          =   315
            Left            =   6180
            TabIndex        =   10
            Top             =   900
            Width           =   690
            _ExtentX        =   1217
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   0
            MaxLength       =   2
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
         Begin EMS.SmartTextBox txtDescMachTypeTo 
            Height          =   315
            Left            =   7320
            TabIndex        =   12
            TabStop         =   0   'False
            Top             =   900
            Width           =   2560
            _ExtentX        =   4524
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   0
            MaxLength       =   0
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
         Begin MSMask.MaskEdBox MskAddress 
            Height          =   315
            Left            =   2115
            TabIndex        =   1
            Top             =   540
            Width           =   690
            _ExtentX        =   1217
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtDescAddress2 
            Height          =   315
            Left            =   7320
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   525
            Width           =   2560
            _ExtentX        =   4524
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   0
            MaxLength       =   0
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
         Begin MSMask.MaskEdBox MskAddress2 
            Height          =   315
            Left            =   6180
            TabIndex        =   4
            Top             =   525
            Width           =   690
            _ExtentX        =   1217
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox MskDate 
            Height          =   315
            Index           =   0
            Left            =   2115
            TabIndex        =   13
            Top             =   1260
            Width           =   1180
            _ExtentX        =   2090
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox MskDate 
            Height          =   315
            Index           =   1
            Left            =   4240
            TabIndex        =   15
            Top             =   1260
            Width           =   1180
            _ExtentX        =   2064
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "สถานะ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6405
            TabIndex        =   31
            Top             =   1320
            Width           =   465
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3920
            TabIndex        =   30
            Top             =   1320
            Width           =   180
         End
         Begin VB.Label Label15 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ พ.1-26"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1200
            TabIndex        =   29
            Top             =   1320
            Width           =   825
         End
         Begin VB.Label lblOrg 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ศูนย์เครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   765
            TabIndex        =   28
            Top             =   600
            Width           =   1260
         End
         Begin VB.Label lblDescMachTypeFrom 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสประเภทเครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   270
            TabIndex        =   27
            Top             =   960
            Width           =   1755
         End
         Begin VB.Label lblYear 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ประจำปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   720
            TabIndex        =   26
            Top             =   240
            Width           =   1305
         End
         Begin VB.Label lblDescMachTypeTo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5920
            TabIndex        =   25
            Top             =   960
            Width           =   225
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5920
            TabIndex        =   23
            Top             =   585
            Width           =   225
         End
      End
      Begin GridEX20.GridEX GridEX1 
         Height          =   4500
         Left            =   120
         TabIndex        =   32
         Top             =   1920
         Width           =   11300
         _ExtentX        =   19923
         _ExtentY        =   7938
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
         FormatStyle(1)  =   "frmEMSS864.frx":0E3B
         FormatStyle(2)  =   "frmEMSS864.frx":0F97
         FormatStyle(3)  =   "frmEMSS864.frx":1047
         FormatStyle(4)  =   "frmEMSS864.frx":10FB
         FormatStyle(5)  =   "frmEMSS864.frx":11D3
         FormatStyle(6)  =   "frmEMSS864.frx":128B
         ImageCount      =   0
         PrinterProperties=   "frmEMSS864.frx":136B
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10275
      TabIndex        =   24
      Top             =   6555
      Width           =   1335
   End
   Begin EMS.uEMSPrintSearch ctlPrintFile 
      Height          =   495
      Left            =   195
      TabIndex        =   20
      Top             =   6495
      Width           =   9765
      _ExtentX        =   17224
      _ExtentY        =   873
   End
End
Attribute VB_Name = "frmEMSS864"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS864"
Private Const SCREEN_ID = "EMSS864"
Private Const TITLE_NAME = "สืบค้นผลการจำหน่ายเครื่องจักรกล ที่อยู่ระหว่างจำหน่ายหรือจำหน่ายแล้ว"
Private Const mDebugMode = True
Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Private Const CONST_COL_COUNT = 17
Private Const CONST_NO = 0
Private Const CONST_ORG_FULLCODE = 1
Private Const CONST_DOH_NO = 2
Private Const CONST_TIMES_NO = 3
Private Const CONST_DOC_NO = 4
Private Const CONST_DOC_DATE = 5
Private Const CONST_PRESENT_VALUE = 6
Private Const CONST_PRICE_MIN = 7
Private Const CONST_PRICE_SALES = 8
Private Const CONST_P126_DOC_NO = 9
Private Const CONST_P126_DOC_DATE = 10
Private Const CONST_DOC_STATUS = 11
Private Const CONST_ANN_COUNT = 12
Private Const CONST_DISPOSAL_METHOD_NAME = 13
Private Const CONST_Org_ID = 14
Private Const CONST_ORG_NAME = 15
Private Const CONST_BUDGET_YEAR = 16

Const TXT_CBO_ALL = "ทั้งหมด"
Const TXT_CBO_IN_PAY = "อยู่ระหว่างจำหน่าย"
Const TXT_CBO_PAY = "จำหน่ายแล้ว"
Const CONST_Y = "1"
Const CONST_N = "2"
Const CONST_OUT_Y = "Y"
Const TXT_DOC_STATUS_Y = "ปรับปรุงทะเบียนแล้ว"
Const TXT_DOC_STATUS_N = "ยังไม่ปรับปรุงทะเบียน"


Private Sub cboStatus_Click()
On Error GoTo ErrHandle
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboStatus_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Call ClearGrid
Call ClearTextBox
Call bSetUI(Initial)
mLock.UnlockUI
If txtYear.enabled Then txtYear.SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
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

Call ClickCalendar(MskDate(Index))
If Not mLock Is Nothing Then mLock.UnlockUI
MskDate(Index).SetFocus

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

Private Sub cmdFind_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Index = 1 Then
   ElseIf Index = 0 Then
      Call ShowPopUpOrg_Addresss(MskAddress2, txtDescAddress2)
      mLock.UnlockUI
      If MskAddress.enabled Then MskAddress.SetFocus
   ElseIf Index = 2 Then
      Call ShowPopUpOrg_Addresss(MskAddress, txtDescAdderss)
      mLock.UnlockUI
      If MskAddress.enabled Then MskAddress.SetFocus
   ElseIf Index = 3 Then
      Call ShowPopUpMachineType(txtTypeCodeFrom, txtDescMachTypeFrom) 'หารหัสประเภทเครื่องจักร
      mLock.UnlockUI
      If txtTypeCodeFrom.enabled Then txtTypeCodeFrom.SetFocus
   ElseIf Index = 4 Then
      Call ShowPopUpMachineType(txtTypeCodeTo, txtDescMachTypeTo) 'หารหัสประเภทเครื่องจักร
      mLock.UnlockUI
      If txtTypeCodeTo.enabled Then txtTypeCodeTo.SetFocus
   End If
   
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

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
If Not ValidateData Then GoTo BEFORE_EXIT
If Not LoadData Then
   ctlPrintFile.enabled = True
   GoTo BEFORE_EXIT
End If
Call bSetUI(Ready)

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

Private Sub ctlPrintFile_BeforePrint()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim pCondition As String
   Dim separateChar As String
   separateChar = ""
   If Len(Trim$(txtYear.Text)) > 0 Then
      pCondition = pCondition & separateChar & lblYear.Caption & " " & txtYear.Text
      separateChar = ","
   End If
   If Len(Trim$(txtDescAdderss.Text)) > 0 Then
      pCondition = pCondition & separateChar & lblOrg.Caption & ":" & MskAddress.Text & " " & txtDescAdderss.Text
      separateChar = ","
   End If
   If Len(Trim$(txtDescAddress2.Text)) > 0 Then
      pCondition = pCondition & separateChar & " ถึง" & ":" & MskAddress.Text & " " & txtDescAddress2.Text
      separateChar = ","
   End If
   If Len(Trim$(txtDescMachTypeFrom.Text)) > 0 Then
      pCondition = pCondition & separateChar & lblDescMachTypeFrom.Caption & ":" & txtTypeCodeFrom.Text & " " & txtDescMachTypeFrom.Text
      separateChar = ","
   End If
   If Len(Trim$(txtDescMachTypeTo.Text)) > 0 Then
      pCondition = pCondition & " " & lblDescMachTypeTo.Caption & " " & txtTypeCodeTo.Text & " " & txtDescMachTypeTo.Text
   End If
   ctlPrintFile.ReportCondition = pCondition
   
   ctlPrintFile.UseDefault = True
   ctlPrintFile.HeaderFormat = "^15|^60|^38|^30|^30|^40|^50|^50|^30|^30|^40|^45|^30|^40;"
   ctlPrintFile.DataFormat = "  ^15|<60|^38|^30|^30|^40|>50|>50|>30|^30|^40|^45|^30|<40;"
   ctlPrintFile.GridData = GridEX1
   ctlPrintFile.DGrd = mCGridEx
   ctlPrintFile.GridArr = mCArray
   ctlPrintFile.ReportName = TITLE_NAME
   ctlPrintFile.SCREEN_NO = SCREEN_ID
   ctlPrintFile.PrintColumn = CONST_COL_COUNT
   Call ctlPrintFile.ReadyPrint
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "ctlPrintFile_BeforePrint")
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

    If Not mCGridEx Is Nothing Then Set mCGridEx = Nothing
    If Not mCArray Is Nothing Then Set mCArray = Nothing
    If Not mLock Is Nothing Then Set mLock = Nothing
    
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

   Call InitForm_Style(Me, True, True, False)
   Call InitialGrid
   Call bSetUI(Initial)
   ctlPrintFile.ReportName = TITLE_NAME
   ctlPrintFile.SCREEN_NO = SCREEN_ID
   
   MskAddress.Text = Format_OrgAddress(gUser.ORG_FULLCODE)
   txtDescAdderss.Text = gUser.Org_Name
   txtYear.Text = gUser.Default_Budget_Year
   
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
Private Sub InitialGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Call Grid_Init_Default(GridEX1, False, True, True)
m_TotalWidth = 21
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำ" & vbCrLf & "ดับ", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสศูนย์เครื่องจักรกล", 5, jgexAlignLeft) 'ORG_FULLCODE
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลข" & vbCrLf & "เครื่องจักรกล", 3, jgexAlignCenter) 'doh_no
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ครั้งที่อนุมัติ", 2, jgexAlignCenter) 'TIMES_NO
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ประกาศ", 3, jgexAlignLeft) 'DOC_NO
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ประกาศ", 2, jgexAlignCenter) 'doc_date
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาประเมินมูลค่าตามสภาพที่เป็นจริง", 5, jgexAlignRight) 'PRESENT_VALUE
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาที่คณะกรรมการประเมินราคาขั้นต่ำกำหนด", 5, jgexAlignRight) 'PRICE_MIN
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาที่ขายได้", 3, jgexAlignRight) 'PRICE_SALES
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ พ. 1-26", 3, jgexAlignLeft) 'P126_DOC_NO
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ พ. 1-26", 2, jgexAlignCenter) 'P126_DOC_DATE
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปรับปรุงทะเบียนแล้วหรือยัง (Y/N)", 5, jgexAlignCenter) 'DOC_STATUS
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนครั้งที่ทำประกาศ", 3, jgexAlignCenter) 'ANN_COUNT
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วิธีจำหน่าย", 4, jgexAlignLeft) 'DISPOSAL_METHOD_NAME
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "Org_ID", 0, jgexAlignCenter, , , False) 'Org_ID
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "Org_Name", 0, jgexAlignCenter, , , False) 'Org_Name
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "BUDGET_YEAR", 0, jgexAlignCenter, , , False) 'BUDGET_YEAR
Call CrateGrid(GridEX1, m_GXColumns, m_TotalWidth)
Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray
Call mCArray.init(CONST_COL_COUNT)
Call mCGridEx.InitObject(GridEX1, mCArray, , False)
mCGridEx.AutoSortColumn = False
mCGridEx.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialGrid")
   Err.Raise gErrhandler.LastErrNo, "InitialGrid", gErrhandler.LastErrMsg
End Sub

Private Function bSetUI(enScrMode As Enum_ScrMode) As Boolean
On Error GoTo ErrHandle
   Select Case enScrMode
      Case Enum_ScrMode.Initial
         ctlPrintFile.enabled = False
         cmdExit.Visible = True: cmdExit.enabled = True
      Case Enum_ScrMode.Ready
         ctlPrintFile.enabled = True
         cmdExit.Visible = True: cmdExit.enabled = True
   End Select
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "bSetUI")
   Err.Raise gErrhandler.LastErrNo, "bSetUI", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim sOrgCode As String, sOrgSubCode As String
Dim sCode As String
Dim Index As Long
Dim sMsg As String
Dim errcode As Long
ValidateData = False


   If Not Validate_Year(txtYear, True) Then
      mLock.UnlockUI
      If txtYear.enabled Then txtYear.SetFocus
      GoTo BEFORE_EXIT
   End If

   If MskAddress.Text <> gConstOrgAddressFormat Then
      Call SplitOrg_Code(MskAddress.Text, sOrgCode, sOrgSubCode)
      MskAddress.Text = sOrgCode & "-" & sOrgSubCode
      If Not Validate_MskOrgAddress(MskAddress, True, lblOrg.Caption & " (จาก)") Then
         mLock.UnlockUI
         If MskAddress.enabled Then MskAddress.SetFocus
         GoTo BEFORE_EXIT
      Else
         If Not GetOrg_ID(MskAddress, lblOrg.Caption & " (จาก)", txtDescAdderss) Then
            mLock.UnlockUI
            If MskAddress.enabled Then MskAddress.SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
   End If
  
   If MskAddress2.Text = gConstOrgAddressFormat Then MskAddress2.Text = MskAddress.Text
  
   If MskAddress2.Text <> gConstOrgAddressFormat Then
      Call SplitOrg_Code(MskAddress2.Text, sOrgCode, sOrgSubCode)
      MskAddress2.Text = sOrgCode & "-" & sOrgSubCode
      If Not Validate_MskOrgAddress(MskAddress2, True, lblOrg.Caption & " (ถึง)") Then
         mLock.UnlockUI
         If MskAddress2.enabled Then MskAddress2.SetFocus
         GoTo BEFORE_EXIT
      Else
         If Not GetOrg_ID(MskAddress2, lblOrg.Caption & " (ถึง)", txtDescAddress2) Then
            mLock.UnlockUI
            If MskAddress2.enabled Then MskAddress2.SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
   End If
  
   If Not CheckOrgFromTo(MskAddress.Text, MskAddress2.Text, lblOrg.Caption & " (จาก)", lblOrg.Caption & " (ถึง)") Then
      Me.enabled = True
      If MskAddress2.enabled Then
         MskAddress2.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If txtTypeCodeFrom.Text <> "" Then
      sMsg = lblDescMachTypeFrom.Caption & " (จาก)"
      If Not Validate_EQ_TypeCode(txtTypeCodeFrom, txtDescMachTypeFrom, sMsg) Then
         mLock.UnlockUI
         If txtTypeCodeFrom.enabled Then txtTypeCodeFrom.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If txtTypeCodeTo.Text = "" Then
      txtTypeCodeTo.Text = txtTypeCodeFrom.Text
   End If
   
   If txtTypeCodeTo.Text <> "" Then
      sMsg = lblDescMachTypeFrom.Caption & " (ถึง)"
      If Trim$(txtTypeCodeTo.Text) = "" Then
         txtTypeCodeTo.Text = txtTypeCodeFrom.Text   ' set  รหัสประเภทเครื่องจักรกล จาก ให้ ถึง
         txtDescMachTypeTo.Text = txtDescMachTypeFrom.Text
         GoTo STEP_OUT_EQ_TYPE
      End If
      
      If Not Validate_EQ_TypeCode(txtTypeCodeTo, txtDescMachTypeTo, sMsg) Then
         mLock.UnlockUI
         If txtTypeCodeTo.enabled Then txtTypeCodeTo.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
STEP_OUT_EQ_TYPE:
       
   If txtTypeCodeTo.Text <> "" And txtTypeCodeFrom.Text <> "" Then
      If val(Replace(Replace(txtTypeCodeFrom.Text, "-", ""), "_", "")) > val(Replace(Replace(txtTypeCodeTo.Text, "-", ""), "_", "")) Then
         Call GetResMsg(0, "ข้อมูลไม่ถูกต้อง" & lblDescMachTypeFrom.Caption & " จาก มากกว่า ถึง", , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtTypeCodeFrom.enabled Then txtTypeCodeFrom.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not Validate_Date(MskDate(0).Text, , , "วันที่ พ.1-26 จาก", , False) Then
      mLock.UnlockUI
      MskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
'   If MskDate(0).Text <> gConstMskDate Then
'      If Not Validate_Date_InBudgetYear(MskDate(0).Text, txtYear.Text) Then
'         mLock.UnlockUI
'         MskDate(0).SetFocus
'         GoTo BEFORE_EXIT
'      End If
'   End If
   
   If Not Validate_Date(MskDate(1).Text, , , "วันที่ พ.1-26 ถึง", , False) Then
      mLock.UnlockUI
      MskDate(1).SetFocus
      GoTo BEFORE_EXIT
   End If
   
'   If MskDate(1).Text <> gConstMskDate Then
'      If Not Validate_Date_InBudgetYear(MskDate(1).Text, txtYear.Text) Then
'         mLock.UnlockUI
'         MskDate(1).SetFocus
'         GoTo BEFORE_EXIT
'      End If
'   End If

   If Not CheckDateFromTo(MskDate(0).Text, MskDate(1).Text, "วันที่พ.1-26 จาก", "วันที่ พ.1-26 ถึง") Then
      Me.enabled = True
      If MskDate(0).enabled Then
         MskDate(0).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
ValidateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function Validate_EQ_TypeCode(txtEQ_TypeCode As SmartTextBox, txtDesc_EQ_TypeCode As SmartTextBox, ByVal pCation As String, Optional ByVal isRequire As Boolean = True) As Boolean
On Error GoTo ErrHandle

Validate_EQ_TypeCode = False

If Not isRequire Then
   If Trim$(txtEQ_TypeCode.Text) = "" Then
      Validate_EQ_TypeCode = True
      GoTo BEFORE_EXIT
   End If
End If

If Trim$(txtEQ_TypeCode.Text) = "" Then
   Call GetResMsg(0, GetMsg(Missing_Data, pCation), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
Else
   If Not IsNumeric(txtEQ_TypeCode.Text) Then
        Call GetResMsg(0, GetMsg(Invalid_Data, pCation), , vbExclamation, MSG_TITLE_EXCLAMATION)
        GoTo BEFORE_EXIT
   End If
End If

If Not Check_Type_machine(txtEQ_TypeCode.Text, pCation) Then
   GoTo BEFORE_EXIT
Else
   If Not GetEQ_Type_Code(txtEQ_TypeCode, txtDesc_EQ_TypeCode, pCation) Then
      GoTo BEFORE_EXIT
   End If
End If

Validate_EQ_TypeCode = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_EQ_TypeCode")
   Err.Raise gErrhandler.LastErrNo, "Validate_EQ_TypeCode", gErrhandler.LastErrMsg
End Function

Private Sub MskAddress_Change()
On Error GoTo ErrHandle

txtDescAdderss.Text = ""
Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskAddress_Change")
   Err.Raise gErrhandler.LastErrNo, "MskAddress_Change", gErrhandler.LastErrMsg
End Sub


Private Sub MskAddress2_Change()
On Error GoTo ErrHandle

txtDescAddress2.Text = ""
Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskAddress2_Change")
   Err.Raise gErrhandler.LastErrNo, "MskAddress2_Change", gErrhandler.LastErrMsg
End Sub

Private Sub MskAddress2_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightMaskEdBox(MskAddress2)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskAddress_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskAddress_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightMaskEdBox(MskAddress)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskAddress_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskAddress_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

If KeyCode = vbKeyReturn Then
   If MskAddress.Text <> gConstOrgAddressFormat Then
      If Not GetOrg_ID(MskAddress, "ศูนย์เครื่องจักรกลจาก", txtDescAdderss) Then GoTo BEFORE_EXIT
   End If
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskAddress_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
   
End Sub

Private Sub MskAddress2_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

If KeyCode = vbKeyReturn Then
   If MskAddress2.Text <> gConstOrgAddressFormat Then
      If Not GetOrg_ID(MskAddress2, "ศูนย์เครื่องจักรกลถึง", txtDescAddress2) Then GoTo BEFORE_EXIT
   End If
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskAddress2_KeyDown")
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


Private Sub MskDate_Change(Index As Integer)
On Error GoTo ErrHandle

Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub

Private Sub txtTypeCodeFrom_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

txtDescMachTypeFrom.Text = ""
Call ClearGrid


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtTypeCodeFrom_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtTypeCodeFrom_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtTypeCodeFrom)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtTypeCodeFrom_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtTypeCodeFrom_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Dim sMsgCaption As String

sMsgCaption = "รหัสประเภทเครื่องจักรกลจาก"

If KeyCode = vbKeyReturn Then
   If Trim$(txtTypeCodeFrom.Text) <> "" Then
      If Not Check_Type_machine(txtTypeCodeFrom.Text, sMsgCaption) Then GoTo BEFORE_EXIT
      If Not GetEQ_Type_Code(txtTypeCodeFrom, txtDescMachTypeFrom, sMsgCaption) Then GoTo BEFORE_EXIT
   End If
End If


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtTypeCodeFrom_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtTypeCodeTo_Change()
On Error GoTo ErrHandle

txtDescMachTypeTo.Text = ""
Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtTypeCodeTo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Function Check_Type_machine(ByVal pType As String, ByVal pCaption As String) As Boolean
On Error GoTo ErrHandle
Check_Type_machine = False
If Len(pType) <> 2 Then
   Call GetResMsg(0, GetMsg(Invalid_Data, pCaption, "[ตัวเลข 2 หลัก]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
End If
Check_Type_machine = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Check_Type_machine")
   Err.Raise gErrhandler.LastErrNo, "Check_Type_machine", gErrhandler.LastErrMsg
End Function

Private Function GetOrg_ID(mskAd As MaskEdBox, ByVal pCaption As String, DescAdderss As SmartTextBox) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pData(10) As String
Dim mServiceName As String
Dim sOrg_Code As String, sOrgSubCode As String
GetOrg_ID = False

Call SplitOrg_Code(mskAd.Text, sOrg_Code, sOrgSubCode)
pSASD = gSaSc.SASDAlloc
If Not modUtil.SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_INT_TYPE", "I") Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_CODE", sOrg_Code) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_SUBCODE", sOrgSubCode) Then GoTo BEFORE_EXIT


mServiceName = "E1_GetOrg"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
   Call GetResMsg(0, GetMsg(No_Data_Found, pCaption), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

pData(0) = SASDGetValue(gSaSc, rcode, "ORG_ID")
pData(1) = SASDGetValue(gSaSc, rcode, "ORG_NAME")
pData(2) = SASDGetValue(gSaSc, rcode, "ORG_CENTER")
pData(3) = SASDGetValue(gSaSc, rcode, "ORG_TASK")
pData(4) = SASDGetValue(gSaSc, rcode, "ORG_LEVEL")
pData(5) = SASDGetValue(gSaSc, rcode, "PRV_ID")
'แก้ไขเกี่ยวกับ ADDRESS แต่ไม่ต้องการให้ index เลื่อน
'pData(6) = SASDGetValue(gSaSc, rcode, "ADDR1")
'pData(7) = SASDGetValue(gSaSc, rcode, "ADDR2")
pData(6) = ""
pData(7) = ""
pData(8) = SASDGetValue(gSaSc, rcode, "ORG_PORTION")
pData(9) = SASDGetValue(gSaSc, rcode, "STATUS")
pData(10) = SASDGetValue(gSaSc, rcode, "ORG_ID_PARENT")

mskAd.Text = sOrg_Code & "-" & sOrgSubCode
mskAd.tag = Trim$(pData(0))
DescAdderss.Text = pData(1)

GetOrg_ID = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetOrg_ID")
   Err.Raise gErrhandler.LastErrNo, "GetOrg_ID", gErrhandler.LastErrMsg
End Function

Private Sub SplitOrg_Code(ByVal pData As String, ByRef sOrgCode As String, ByRef sOrgSubCode As String)
On Error GoTo ErrHandle

sOrgCode = Mid$(pData, 1, 3)
sOrgSubCode = Mid$(pData, 5, 2)

sOrgCode = Replace(sOrgCode, "_", "0")
sOrgSubCode = Replace(sOrgSubCode, "_", "0")

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SplitOrg_Code")
   Err.Raise gErrhandler.LastErrNo, "SplitOrg_Code", gErrhandler.LastErrMsg
End Sub

Private Function GetEQ_Type_Code(txtEqType As SmartTextBox, txtDescEqType As SmartTextBox, ByVal pCation As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim sEQ_Type As String
Dim pData(1) As String
Dim mServiceName As String
GetEQ_Type_Code = False

sEQ_Type = Trim$(txtEqType.Text)

pSASD = gSaSc.SASDAlloc
If Not modUtil.SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE", sEQ_Type) Then GoTo BEFORE_EXIT

mServiceName = "E1_GetEquipType"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT

sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
   txtDescEqType.Text = ""
   Call GetResMsg(0, GetMsg(No_Data_Found, vbNewLine & pCation), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

pData(0) = SASDGetValue(gSaSc, rcode, "EQ_TYPE_NAME")
pData(1) = SASDGetValue(gSaSc, rcode, "EQ_TYPE_NAME_EN")
txtDescEqType.Text = pData(0)

GetEQ_Type_Code = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetEQ_Type_Code")
   Err.Raise gErrhandler.LastErrNo, "GetEQ_Type_Code", gErrhandler.LastErrMsg
End Function

Private Sub ClearGrid()
On Error GoTo ErrHandle

   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEx.Rebind
   End If
   
   ctlPrintFile.enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ShowPopUpOrg_Addresss(mskAd As MaskEdBox, DescAdderss As SmartTextBox)
On Error GoTo ErrHandle
Dim Frm As frmEMSS815
Dim sOrgCode As String
Set Frm = New frmEMSS815

Frm.gAMPHUR_LEVEL = "Y"
Frm.gService_Type = gUser.Org_Level
Frm.gService_Option = gOrgIntType.Internal
Frm.gWITH_IN_ORG_LOGIN = FLAG_N
Frm.gINCLUDE_SUB_ORG = FLAG_Y
Frm.gCase = gConstCaseE8_EMSS805
Frm.gSCREEN_ID = "EMSS815"
Frm.gTITLE_NAME = "ค้นหา" & lblOrg.Caption
Frm.show vbModal
If Not Frm.SelectCancel Then
   sOrgCode = Frm.gORG_CODE
   sOrgCode = sOrgCode & "-" & Frm.gORG_SUBCODE
   mskAd.Text = sOrgCode
   mskAd.tag = Frm.gORG_ID
   DescAdderss.Text = Frm.gOrg_Name
   mLock.UnlockUI
   If mskAd.enabled Then mskAd.SetFocus
End If

Unload Frm

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOrg_Addresss")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
End Sub

Private Sub ShowPopUpMachineType(typeCode As SmartTextBox, typeDesc As SmartTextBox)
On Error GoTo ErrHandle
Dim t As SmartTextBox
Set t = typeCode
Dim Frm As frmEMSS814 'ค้นรหัสประเภท
Set Frm = New frmEMSS814
Frm.gCase = gConstCaseTYPE_MACHINE
Frm.gSCREEN_ID = "EMSS814"
Frm.gTITLE_NAME = "ค้นหา" & lblDescMachTypeFrom.Caption
Load Frm
If Frm.gLoadForm Then
   Frm.show vbModal
   If Frm.gConfirm Then
      typeCode.Text = Frm.gEQ_TYPE_CODE
      typeDesc.Text = Frm.gEQ_TYPE_NAME
      Call ClearGrid
   End If
End If
Unload Frm

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpMachineType")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpMachineType", gErrhandler.LastErrMsg
End Sub

Private Sub ClearTextBox()
On Error GoTo ErrHandle
Dim obj As control
            
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
   Next
     
   MskAddress.Text = gConstOrgAddressFormat
   MskAddress2.Text = gConstOrgAddressFormat
   MskDate(0).Text = gConstMskDate
   MskDate(1).Text = gConstMskDate
   cboStatus.Text = "ทั้งหมด"
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearTextBox")
   Err.Raise gErrhandler.LastErrNo, "ClearTextBox", gErrhandler.LastErrMsg
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim lngRowCount As Long
   Dim sData As String
   Dim pData() As String
   Dim i As Long
   Dim sMaskDate As String
   
   Dim in_BUDGET_EQUIPT_TYPE As String
   Dim in_BUDGET_YEAR As String
   Dim in_ORG_CODE_FROM As String
   Dim in_ORG_CODE_TO As String
   Dim in_EQ_TYPE_CODE_FROM As String
   Dim in_EQ_TYPE_CODE_TO As String
   Dim in_P126_DATE_FROM As String
   Dim in_P126_DATE_TO As String
   Dim in_DISPOSAL_STATUS As String
   
   Dim out_Org_ID As String
   Dim out_ORG_FULLCODE As String
   Dim out_ORG_NAME As String
   Dim out_DOH_NO As String
   Dim out_TIMES_NO As String
   Dim out_BUDGET_YEAR As String
   Dim out_DOC_NO As String
   Dim out_DOC_DATE As String
   Dim out_PRESENT_VALUE As String
   Dim out_PRICE_MIN As String
   Dim out_PRICE_SALES As String
   Dim out_P126_DOC_NO As String
   Dim out_P126_DOC_DATE As String
   Dim out_DOC_STATUS As String
   Dim out_ANN_COUNT As String
   Dim out_DISPOSAL_METHOD_NAME As String

   Dim lng_ORG_ID As Long
   Dim lng_ORG_FULLCODE As Long
   Dim lng_ORG_NAME As Long
   Dim lng_DOH_NO As Long
   Dim lng_TIMES_NO As Long
   Dim lng_BUDGET_YEAR As Long
   Dim lng_DOC_NO As Long
   Dim lng_DOC_DATE As Long
   Dim lng_PRESENT_VALUE As Long
   Dim lng_PRICE_MIN As Long
   Dim lng_PRICE_SALES As Long
   Dim lng_P126_DOC_NO As Long
   Dim lng_P126_DOC_DATE As Long
   Dim lng_DOC_STATUS As Long
   Dim lng_ANN_COUNT As Long
   Dim lng_DISPOSAL_METHOD_NAME As Long

   Dim mServiceName As String
   Dim blnEOF As Boolean
   Dim sSplit As Variant
   Dim blnFlagOverLimitRows As Boolean
   
   LoadData = False
   mCArray.Clear
   in_BUDGET_YEAR = Trim$(txtYear.Text)
'   in_BUDGET_YEAR = (val(in_BUDGET_YEAR) - 1) & ""
   If MskAddress.Text <> gConstOrgAddressFormat Then
      in_ORG_CODE_FROM = Replace$(Trim$(MskAddress.Text), "-", "")
   End If
   If MskAddress2.Text <> gConstOrgAddressFormat Then
      in_ORG_CODE_TO = Replace$(Trim$(MskAddress2.Text), "-", "")
   End If
   
   If Trim$(txtTypeCodeFrom.Text) <> "" Then
      in_EQ_TYPE_CODE_FROM = Trim$(txtTypeCodeFrom.Text)
      in_EQ_TYPE_CODE_TO = Trim$(txtTypeCodeTo.Text)
   End If

pSASD = gSaSc.SASDAlloc
If Not modUtil.SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIPT_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", in_BUDGET_YEAR) Then GoTo BEFORE_EXIT


If in_ORG_CODE_FROM <> "" Then
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_CODE_FROM", in_ORG_CODE_FROM) Then GoTo BEFORE_EXIT
End If

If in_ORG_CODE_TO <> "" Then
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_CODE_TO", in_ORG_CODE_TO) Then GoTo BEFORE_EXIT
Else
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_CODE_TO", in_ORG_CODE_FROM) Then GoTo BEFORE_EXIT
End If

If in_EQ_TYPE_CODE_FROM <> "" And in_EQ_TYPE_CODE_TO <> "" Then
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_FROM", in_EQ_TYPE_CODE_FROM) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_TO", in_EQ_TYPE_CODE_TO) Then GoTo BEFORE_EXIT
End If

sMaskDate = ""
If MskDate(0).Text <> gConstMskDate Then
   If Validate_Date_MaskEd(MskDate(0), "วันที่ พ.1-26 จาก", True) Then
      sMaskDate = DateDMY2YMD(MskDate(0).Text)
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "P126_DATE_FROM", sMaskDate) Then GoTo BEFORE_EXIT
   End If
End If

sMaskDate = ""
If MskDate(1).Text <> gConstMskDate Then
   If Validate_Date_MaskEd(MskDate(1), "วันที่ พ.1-26 ถึง", True) Then
      sMaskDate = DateDMY2YMD(MskDate(1).Text)
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "P126_DATE_TO", sMaskDate) Then GoTo BEFORE_EXIT
   End If
End If

If cboStatus.Text <> "" Then
   If Trim(cboStatus.Text) <> TXT_CBO_ALL Then
      If Trim(cboStatus.Text) = TXT_CBO_IN_PAY Then
         in_DISPOSAL_STATUS = CONST_Y
      Else
         in_DISPOSAL_STATUS = CONST_N
      End If
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "DISPOSAL_STATUS", in_DISPOSAL_STATUS) Then GoTo BEFORE_EXIT
   End If
End If

mServiceName = "E8_SrhEqStatusDisposal"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
sData = gSaSc.SASDGetValue(rcode, RET_CODE)

If val(sData) = RET_DATA_NOT_FOUND Then
   mCGridEx.Rebind
   Call GetResMsg(0, GetMsg(No_Data_Found, ""), , vbInformation, MSG_TITLE_INFORMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) = RET_OVER_MAX_LIMIT_ROW Then  ' มีข้อมูลเกิน limit ที่ตั้งไว้

   blnFlagOverLimitRows = True
   
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, RET_MSG)
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

out_ORG_FULLCODE = SASDGetValue(gSaSc, rcode, "ORG_FULLCODE")
out_ORG_NAME = SASDGetValue(gSaSc, rcode, "ORG_NAME")
out_DOH_NO = SASDGetValue(gSaSc, rcode, "DOH_NO")
out_TIMES_NO = SASDGetValue(gSaSc, rcode, "TIMES_NO")

out_BUDGET_YEAR = SASDGetValue(gSaSc, rcode, "BUDGET_YEAR")
out_DOC_NO = SASDGetValue(gSaSc, rcode, "DOC_NO")
out_DOC_DATE = SASDGetValue(gSaSc, rcode, "DOC_DATE")
out_PRESENT_VALUE = SASDGetValue(gSaSc, rcode, "PRESENT_VALUE")

out_PRICE_MIN = SASDGetValue(gSaSc, rcode, "PRICE_MIN")
out_PRICE_SALES = SASDGetValue(gSaSc, rcode, "PRICE_SALES")
out_P126_DOC_NO = SASDGetValue(gSaSc, rcode, "P126_DOC_NO")
out_P126_DOC_DATE = SASDGetValue(gSaSc, rcode, "P126_DOC_DATE")
out_DOC_STATUS = SASDGetValue(gSaSc, rcode, "DOC_STATUS")
out_ANN_COUNT = SASDGetValue(gSaSc, rcode, "ANN_COUNT")
out_DISPOSAL_METHOD_NAME = SASDGetValue(gSaSc, rcode, "DISPOSAL_METHOD_NAME")

lngRowCount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))
ReDim pData(CONST_COL_COUNT - 1) As String

    lng_ORG_ID = 1
    lng_ORG_FULLCODE = 1
    lng_ORG_NAME = 1
    lng_DOH_NO = 1
    lng_TIMES_NO = 1
    lng_BUDGET_YEAR = 1
    lng_DOC_NO = 1
    lng_DOC_DATE = 1
    lng_PRESENT_VALUE = 1
    lng_PRICE_MIN = 1
    lng_PRICE_SALES = 1
    lng_P126_DOC_NO = 1
    lng_P126_DOC_DATE = 1
    lng_DOC_STATUS = 1
    lng_ANN_COUNT = 1
    lng_DISPOSAL_METHOD_NAME = 1
   
For i = 1 To lngRowCount

      pData(CONST_NO) = i & ""
      pData(CONST_ORG_NAME) = Trim$(GetParam(out_ORG_NAME, lng_ORG_NAME, blnEOF))
      pData(CONST_ORG_FULLCODE) = Format_OrgAddress(Trim$(GetParam(out_ORG_FULLCODE, lng_ORG_FULLCODE, blnEOF)), True)
      pData(CONST_ORG_FULLCODE) = pData(CONST_ORG_FULLCODE) & ":" & pData(CONST_ORG_NAME)
      pData(CONST_DOH_NO) = Format_Machine(Trim$(GetParam(out_DOH_NO, lng_DOH_NO, blnEOF)), True)
      pData(CONST_TIMES_NO) = Trim$(GetParam(out_TIMES_NO, lng_TIMES_NO, blnEOF))
      pData(CONST_BUDGET_YEAR) = Trim$(GetParam(out_BUDGET_YEAR, lng_BUDGET_YEAR, blnEOF))
      pData(CONST_DOC_NO) = Trim$(GetParam(out_DOC_NO, lng_DOC_NO, blnEOF))
      pData(CONST_DOC_DATE) = Trim$(GetParam(out_DOC_DATE, lng_DOC_DATE, blnEOF))
      If pData(CONST_DOC_DATE) <> "" Then
         pData(CONST_DOC_DATE) = ThaiDate(pData(CONST_DOC_DATE), True)
      End If
      pData(CONST_PRESENT_VALUE) = Trim$(GetParam(out_PRESENT_VALUE, lng_PRESENT_VALUE, blnEOF))
      pData(CONST_PRESENT_VALUE) = Format_Number(Trim$(pData(CONST_PRESENT_VALUE)), 2, True)
      
      pData(CONST_PRICE_MIN) = Trim$(GetParam(out_PRICE_MIN, lng_PRICE_MIN, blnEOF))
      pData(CONST_PRICE_MIN) = Format_Number(Trim$(pData(CONST_PRICE_MIN)), 2, True)
      
      pData(CONST_PRICE_SALES) = Trim$(GetParam(out_PRICE_SALES, lng_PRICE_SALES, blnEOF))
      pData(CONST_PRICE_SALES) = Format_Number(Trim$(pData(CONST_PRICE_SALES)), 2, True)
      
      pData(CONST_P126_DOC_NO) = Trim$(GetParam(out_P126_DOC_NO, lng_P126_DOC_NO, blnEOF))
      pData(CONST_P126_DOC_DATE) = Trim$(GetParam(out_P126_DOC_DATE, lng_P126_DOC_DATE, blnEOF))
       If pData(CONST_P126_DOC_DATE) <> "" Then
         pData(CONST_P126_DOC_DATE) = ThaiDate(pData(CONST_P126_DOC_DATE), True)
      End If
      
      pData(CONST_DOC_STATUS) = Trim$(GetParam(out_DOC_STATUS, lng_DOC_STATUS, blnEOF))
      If Trim(pData(CONST_DOC_STATUS)) = CONST_OUT_Y Then
         pData(CONST_DOC_STATUS) = TXT_DOC_STATUS_Y
      Else
         pData(CONST_DOC_STATUS) = TXT_DOC_STATUS_N
      End If
      pData(CONST_ANN_COUNT) = Trim$(GetParam(out_ANN_COUNT, lng_ANN_COUNT, blnEOF))
      pData(CONST_DISPOSAL_METHOD_NAME) = Trim$(GetParam(out_DISPOSAL_METHOD_NAME, lng_DISPOSAL_METHOD_NAME, blnEOF))
   mCArray.Add pData
Next
mCGridEx.Rebind

If blnFlagOverLimitRows Then
   'Call GetResMsg(0, GetMsg(Over_Limit_Data_Return, "[" & lngRowCount & " Record]" & vbNewLine), , vbInformation, MSG_TITLE_INFORMATION)
   Call ShowMsgOverLimitRows(gSaSc, lngRowCount)
End If

LoadData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub txtTypeCodeTo_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtTypeCodeTo)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtTypeCodeTo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtTypeCodeTo_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Dim sMsgCaption As String

sMsgCaption = "รหัสประเภทเครื่องจักรกลถึง"

If KeyCode = vbKeyReturn Then
   If Trim$(txtTypeCodeTo.Text) <> "" Then
      If Not Check_Type_machine(txtTypeCodeTo.Text, sMsgCaption) Then GoTo BEFORE_EXIT
      If Not GetEQ_Type_Code(txtTypeCodeTo, txtDescMachTypeTo, sMsgCaption) Then GoTo BEFORE_EXIT
   End If
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtTypeCodeTo_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_Change()
On Error GoTo ErrHandle

Call ClearGrid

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
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

