VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS839 
   Appearance      =   0  'Flat
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "สอบถามข้อมูลเครื่องจักรฯที่ขอจำหน่าย"
   ClientHeight    =   7095
   ClientLeft      =   2325
   ClientTop       =   1620
   ClientWidth     =   11850
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7095
   ScaleWidth      =   11850
   ShowInTaskbar   =   0   'False
   Begin VB.Frame fraButtom 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "Frame4"
      Height          =   570
      Left            =   45
      TabIndex        =   20
      Top             =   6525
      Width           =   11445
      Begin VB.CommandButton cmdExit 
         Caption         =   "ออก"
         Height          =   375
         Left            =   10080
         TabIndex        =   24
         Top             =   45
         Width           =   1335
      End
      Begin EMS.uEMSPrintSearch ctlPrintFile 
         Height          =   495
         Left            =   120
         TabIndex        =   18
         Top             =   30
         Width           =   9765
         _ExtentX        =   17224
         _ExtentY        =   873
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6540
      Left            =   45
      TabIndex        =   19
      Top             =   -45
      Width           =   11550
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการสืบค้น"
         Height          =   1845
         Left            =   120
         TabIndex        =   21
         Top             =   160
         Width           =   11300
         Begin VB.ComboBox cboPay 
            Height          =   315
            ItemData        =   "frmEMSS839.frx":0000
            Left            =   6120
            List            =   "frmEMSS839.frx":000D
            TabIndex        =   15
            Text            =   "ทั้งหมด"
            Top             =   1330
            Width           =   2115
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Index           =   0
            Left            =   6800
            TabIndex        =   5
            TabStop         =   0   'False
            Top             =   585
            Width           =   375
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Index           =   5
            Left            =   3270
            TabIndex        =   14
            TabStop         =   0   'False
            Top             =   1330
            Width           =   375
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Index           =   4
            Left            =   6800
            TabIndex        =   11
            TabStop         =   0   'False
            Top             =   960
            Width           =   375
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   9960
            TabIndex        =   16
            Top             =   165
            Width           =   1200
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   9960
            TabIndex        =   17
            Top             =   615
            Width           =   1200
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Index           =   3
            Left            =   2685
            TabIndex        =   8
            TabStop         =   0   'False
            Top             =   960
            Width           =   375
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Index           =   2
            Left            =   2685
            TabIndex        =   2
            TabStop         =   0   'False
            Top             =   585
            Width           =   375
         End
         Begin EMS.SmartTextBox txtDescAdderss 
            Height          =   315
            Left            =   3090
            TabIndex        =   3
            TabStop         =   0   'False
            Top             =   585
            Width           =   2625
            _ExtentX        =   4630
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
            Left            =   2025
            TabIndex        =   7
            Top             =   960
            Width           =   645
            _ExtentX        =   1138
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
            Left            =   3090
            TabIndex        =   9
            TabStop         =   0   'False
            Top             =   960
            Width           =   2625
            _ExtentX        =   4630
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
            Left            =   2025
            TabIndex        =   0
            Top             =   210
            Width           =   645
            _ExtentX        =   1138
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
            Left            =   6120
            TabIndex        =   10
            Top             =   960
            Width           =   645
            _ExtentX        =   1138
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
            Left            =   7200
            TabIndex        =   12
            TabStop         =   0   'False
            Top             =   960
            Width           =   2625
            _ExtentX        =   4630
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
            Left            =   2025
            TabIndex        =   1
            Top             =   585
            Width           =   645
            _ExtentX        =   1138
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox MskMachine 
            Height          =   315
            Left            =   2025
            TabIndex        =   13
            Top             =   1330
            Width           =   1200
            _ExtentX        =   2117
            _ExtentY        =   556
            _Version        =   393216
            MaxLength       =   12
            Mask            =   "##-####-##-#"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtDescAdderss2 
            Height          =   315
            Left            =   7200
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   585
            Width           =   2625
            _ExtentX        =   4630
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
            Left            =   6120
            TabIndex        =   4
            Top             =   585
            Width           =   645
            _ExtentX        =   1138
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "สถานะเครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4660
            TabIndex        =   29
            Top             =   1395
            Width           =   1380
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5860
            TabIndex        =   28
            Top             =   645
            Width           =   180
         End
         Begin VB.Label Label12 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเลขเครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   360
            TabIndex        =   27
            Top             =   1390
            Width           =   1560
         End
         Begin VB.Label lblDescMachTypeTo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5860
            TabIndex        =   26
            Top             =   1020
            Width           =   180
         End
         Begin VB.Label lblYear 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ประจำปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   615
            TabIndex        =   25
            Top             =   270
            Width           =   1305
         End
         Begin VB.Label lblDescMachTypeFrom 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสประเภทเครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   165
            TabIndex        =   23
            Top             =   1020
            Width           =   1755
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ศูนย์เครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   660
            TabIndex        =   22
            Top             =   645
            Width           =   1260
         End
      End
      Begin GridEX20.GridEX GridEX1 
         Height          =   4360
         Left            =   120
         TabIndex        =   30
         Top             =   2040
         Width           =   11300
         _ExtentX        =   19923
         _ExtentY        =   7699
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
         FormatStyle(1)  =   "frmEMSS839.frx":0036
         FormatStyle(2)  =   "frmEMSS839.frx":0192
         FormatStyle(3)  =   "frmEMSS839.frx":0242
         FormatStyle(4)  =   "frmEMSS839.frx":02F6
         FormatStyle(5)  =   "frmEMSS839.frx":03CE
         FormatStyle(6)  =   "frmEMSS839.frx":0486
         ImageCount      =   0
         PrinterProperties=   "frmEMSS839.frx":0566
      End
   End
End
Attribute VB_Name = "frmEMSS839"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS839"
Private Const SCREEN_ID = "EMSS839"
Private Const TITLE_NAME = "สืบค้น ค่าเช่ารวม,ค่าใช้จ่ายรวม, มิเตอร์สะสม ของเครื่องจักรกลตลอดอายุ"
Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Private Const CONST_COL_COUNT = 8
'Const CONST_ORG_CODE_SCODE = 0
Const CONST_ORG_NAME = 0
Const CONST_DOH_NO = 1
Const CONST_EQ_TYPE_NAME = 2
'Const CONST_EQ_CAP_NAME = 0
'Const CONST_BUDGET_YEAR = 0
Const CONST_CHASSIS_NUM = 3
Const CONST_ENGINE_NUM = 4
Const CONST_RENT_AMOUNT = 5
Const CONST_EXPENSE_AMOUNT = 6
Const CONST_TOTAL_METER = 7

Const CONST_A = "A"
Const CONST_B = "B"
Const TXT_CBO_ALL = "ทั้งหมด"
Const TXT_CBO_PAY = "จำหน่ายแล้ว"
Const TXT_CBO_UN_PAY = "ยังไม่จำหน่าย"

Private Sub cboPay_Click()
On Error GoTo ErrHandle
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboPay_Click")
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
Call ClearMachine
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

Private Sub ClearMachine()
On Error GoTo ErrHandle

   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
      MskMachine.Mask = gConstMachineMask9
      MskMachine.Text = gConstMachineFormat9
   Else ' นอกเงินทุน
      MskMachine.Mask = gConstMachineMask8
      MskMachine.Text = gConstMachineFormat8
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearMachine")
   Err.Raise gErrhandler.LastErrNo, "ClearMachine", gErrhandler.LastErrMsg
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
      'frmEMSS815.Show 1 'หาหน่วยงาน
      Call ShowPopUpOrg_Addresss(MskAddress2, txtDescAdderss2)
   ElseIf Index = 2 Then
      'frmEMSS815.Show 1 'หาหน่วยงาน
      Call ShowPopUpOrg_Addresss(MskAddress, txtDescAdderss)
   ElseIf Index = 3 Then
      Call ShowPopUpMachineType(txtTypeCodeFrom, txtDescMachTypeFrom) 'หารหัสประเภทเครื่องจักร
   ElseIf Index = 4 Then
      Call ShowPopUpMachineType(txtTypeCodeTo, txtDescMachTypeTo) 'หารหัสประเภทเครื่องจักร
   ElseIf Index = 5 Then
      Call ShowPopUpMachine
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

Private Sub ShowPopUpMachine()
On Error GoTo ErrHandle
Dim Frm As frmEMSS821
Dim sMachine As String
Set Frm = New frmEMSS821
Frm.gCase = gconstCaseQUERY
Load Frm
Frm.show vbModal
If Frm.gConfirm Then
   sMachine = Frm.gDOH_NO
   Unload Frm
   mLock.UnlockUI
   MskMachine.Text = sMachine
   Call ClearGrid
   If MskMachine.enabled Then MskMachine.SetFocus
Else
   Unload Frm
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpMachine")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpMachine", gErrhandler.LastErrMsg
End Sub


Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

If Not ValidateData Then GoTo BEFORE_EXIT
If Not GetDefineAge Then GoTo BEFORE_EXIT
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
   If Len(Trim$(txtDescAdderss2.Text)) > 0 Then
      pCondition = pCondition & separateChar & "ถึง" & ":" & MskAddress2.Text & " " & txtDescAdderss2.Text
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
   
   ctlPrintFile.UseDefault = False
   ctlPrintFile.FontSize = 10
   ctlPrintFile.HeaderFormat = "^16|^12|^20|^9|^12|^9|^9|^9;"
   ctlPrintFile.DataFormat = "<16|^12|<20|<9|<12|>9|>9|>9;"
   ctlPrintFile.MarginLeft = 700
   ctlPrintFile.MarginRight = 700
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
   Call ClearMachine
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
Dim i As Long
Dim j As Long
Dim nRows As Long

'GridEX1.เครื่องตัดหญ้าแบบสะพาย
Dim colNew As JSColumn
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Call Grid_Init_Default(GridEX1, False, True, True)

   m_TotalWidth = 15
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกล", 5, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 3, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อเครื่องจักรกล", 5, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขตัวรถ", 2, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องยนต์", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รวมค่าเช่า", 2, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รวมค่าซ่อม", 2, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "มิเตอร์สะสม", 2, jgexAlignRight)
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
         cmdExit.Visible = True: cmdExit.enabled = True
         ctlPrintFile.enabled = False
      Case Enum_ScrMode.Ready
         cmdExit.Visible = True: cmdExit.enabled = True
         ctlPrintFile.enabled = True
   End Select
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "bSetUI")
   Err.Raise gErrhandler.LastErrNo, "bSetUI", gErrhandler.LastErrMsg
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

Private Sub MskAddress2_Change()
On Error GoTo ErrHandle


txtDescAdderss2.Text = ""
Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskAddress_Change")
   Err.Raise gErrhandler.LastErrNo, "MskAddress_Change", gErrhandler.LastErrMsg
End Sub

Private Sub MskAddress2_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightMaskEdBox(MskAddress2)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskAddress2_GotFocus")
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
      If Not GetOrg_ID(MskAddress, "ศูนย์เครื่องจักรกล จาก", txtDescAdderss) Then GoTo BEFORE_EXIT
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
      If Not GetOrg_ID(MskAddress2, "ศูนย์เครื่องจักรกล ถึง", txtDescAdderss2) Then GoTo BEFORE_EXIT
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

Private Sub MskMachine_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(MskMachine)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskMachine_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "MskMachine_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub MskMachine_KeyDown(KeyCode As Integer, Shift As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If KeyCode = vbKeyReturn Then
      If MskMachine.Text <> gConstMachineFormat8 Or MskMachine.Text <> gConstMachineFormat9 Then
         'Check DohNo
      End If
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskMachine_KeyDown")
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
   Call ClearGrid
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
mLock.UnlockUI
'If typeCode.Enabled Then typeCode.SetFocus

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpMachineType")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpMachineType", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle

   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEx.Rebind
   End If
   ctlPrintFile.ClearField
   ctlPrintFile.enabled = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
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

Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearTextBox")
   Err.Raise gErrhandler.LastErrNo, "ClearTextBox", gErrhandler.LastErrMsg
End Sub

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
      If Not Validate_MskOrgAddress(MskAddress, True, lblOrg.Caption) Then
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
         If Not GetOrg_ID(MskAddress2, lblOrg.Caption & " (จาก)", txtDescAdderss2) Then
            mLock.UnlockUI
            If MskAddress2.enabled Then MskAddress2.SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
   End If

   If Not CheckOrgFromTo(MskAddress.Text, MskAddress2.Text, lblOrg.Caption & " (จาก)", lblOrg.Caption & " (ถึง)") Then
      Me.enabled = True
      If MskAddress2.enabled Then MskAddress2.SetFocus
      GoTo BEFORE_EXIT
   End If
''############################## รหัสประเภทเครื่องจักรกล ########################################
   If Trim$(txtTypeCodeFrom.Text) = "" And Trim$(txtTypeCodeTo.Text) = "" Then GoTo STEP_MACHINE
      
   sMsg = lblDescMachTypeFrom.Caption & " (จาก)"
   If Not Validate_EQ_TypeCode(txtTypeCodeFrom, txtDescMachTypeFrom, sMsg) Then
      mLock.UnlockUI
      If txtTypeCodeFrom.enabled Then txtTypeCodeFrom.SetFocus
      GoTo BEFORE_EXIT
   End If
   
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
      
STEP_OUT_EQ_TYPE:
      
      If val(Replace(Replace(txtTypeCodeFrom.Text, "-", ""), "_", "")) > val(Replace(Replace(txtTypeCodeTo.Text, "-", ""), "_", "")) Then
         Call GetResMsg(0, "ข้อมูลไม่ถูกต้อง" & lblDescMachTypeFrom.Caption & " จาก มากกว่า ถึง", , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtTypeCodeFrom.enabled Then txtTypeCodeFrom.SetFocus
         GoTo BEFORE_EXIT
      End If
      
STEP_MACHINE:
If Not Validate_MskMachine(MskMachine, False, "หมายเลขเครื่องจักรกล") Then
   mLock.UnlockUI
   If MskMachine.enabled Then MskMachine.SetFocus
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
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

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


Private Function GetDefineAge() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pData(2) As String
Dim sYear As String
Dim sMsgThai As String
Dim mServiceName As String
GetDefineAge = False


sYear = Trim$(txtYear.Text)

pSASD = gSaSc.SASDAlloc
If Not modUtil.SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sYear) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
mServiceName = "E8_GetDefineAge"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
If rcode <= 0 Then
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
   sMsgThai = "จำนวนเท่าของอายุการใช้งานมาตรฐาน" & vbNewLine & "กรุณากำหนดจำนวนเท่าของอายุการใช้งานมาตรฐานก่อน"
   Call GetResMsg(0, GetMsg(No_Data_Found, sMsgThai), , vbInformation, MSG_TITLE_INFORMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

GetDefineAge = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetDefineAge")
   Err.Raise gErrhandler.LastErrNo, "GetDefineAge", gErrhandler.LastErrMsg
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
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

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
Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim lngRowCount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim in_SERVICE_OPTION As String
Dim in_DOC_NO As String
Dim in_BUDGET_YEAR As String
Dim in_Org_ID As String
Dim in_DOH_NO As String
Dim in_EQ_TYPE_CODE_FROM As String
Dim in_EQ_TYPE_CODE_TO As String
Dim in_FLAG_EXCEED As String
Dim in_ORG_CODE_FROM As String
Dim in_ORG_CODE_TO As String
Dim in_DISPOSAL_FLAG As String

Dim out_ORG_CODE_SCODE As String
Dim out_ORG_NAME As String
Dim out_DOH_NO As String
Dim out_EQ_TYPE_NAME As String
Dim out_EQ_CAP_NAME  As String
Dim out_BUDGET_YEAR As String
Dim out_CHASSIS_NUM As String
Dim out_ENGINE_NUM As String
Dim out_RENT_AMOUNT As String
Dim out_EXPENSE_AMOUNT As String
Dim out_TOTAL_METER As String


Dim lng_ORG_CODE_SCODE As Long
Dim lng_ORG_NAME As Long
Dim lng_DOH_NO As Long
Dim lng_EQ_TYPE_NAME As Long
Dim lng_EQ_CAP_NAME As Long
Dim lng_BUDGET_YEAR As Long
Dim lng_CHASSIS_NUM As Long
Dim lng_ENGINE_NUM As Long
Dim lng_RENT_AMOUNT As Long
Dim lng_EXPENSE_AMOUNT As Long
Dim lng_TOTAL_METER As Long


Dim mServiceName As String
Dim blnEOF As Boolean
Dim sSplit As Variant
Dim blnFlagOverLimitRows As Boolean


LoadData = False
mCArray.Clear

in_SERVICE_OPTION = "1"
in_BUDGET_YEAR = Trim$(txtYear.Text)
If MskAddress.Text <> gConstOrgAddressFormat Then
   in_Org_ID = Trim$(MskAddress.tag)
End If

If Trim$(txtTypeCodeFrom.Text) <> "" Then
   in_EQ_TYPE_CODE_FROM = Trim$(txtTypeCodeFrom.Text)
   in_EQ_TYPE_CODE_TO = Trim$(txtTypeCodeTo.Text)
End If

in_DOH_NO = Replace$(Format_Machine(MskMachine.Text, False), "_", "")

If MskAddress.Text <> gConstOrgAddressFormat Then
      in_ORG_CODE_FROM = Replace$(Trim$(MskAddress.Text), "-", "")
End If
If MskAddress2.Text <> gConstOrgAddressFormat Then
      in_ORG_CODE_TO = Replace$(Trim$(MskAddress2.Text), "-", "")
End If

pSASD = gSaSc.SASDAlloc
If Not modUtil.SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", in_SERVICE_OPTION) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", in_BUDGET_YEAR) Then GoTo BEFORE_EXIT

If in_DOC_NO <> "" Then
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "DOC_NO", in_DOC_NO) Then GoTo BEFORE_EXIT
End If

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

If in_DOH_NO <> "" Then
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "DOH_NO", in_DOH_NO) Then GoTo BEFORE_EXIT
End If

If in_FLAG_EXCEED <> "" Then
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "FLAG_EXCEED", in_FLAG_EXCEED) Then GoTo BEFORE_EXIT
End If

If cboPay.Text <> "" Then
   If Trim(cboPay.Text) <> TXT_CBO_ALL Then
      If Trim(cboPay.Text) = TXT_CBO_PAY Then
         in_DISPOSAL_FLAG = CONST_A
      Else
         in_DISPOSAL_FLAG = CONST_B
      End If
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "DISPOSAL_FLAG", in_DISPOSAL_FLAG) Then GoTo BEFORE_EXIT
   End If
End If

mServiceName = "E8_SrhEquipSumValue"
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

out_ORG_CODE_SCODE = SASDGetValue(gSaSc, rcode, "ORG_CODE_SCODE")
out_ORG_NAME = SASDGetValue(gSaSc, rcode, "ORG_NAME")
out_DOH_NO = SASDGetValue(gSaSc, rcode, "DOH_NO")
out_EQ_TYPE_NAME = SASDGetValue(gSaSc, rcode, "EQ_TYPE_NAME")
out_EQ_CAP_NAME = SASDGetValue(gSaSc, rcode, "EQ_CAP_NAME")
out_BUDGET_YEAR = SASDGetValue(gSaSc, rcode, "BUDGET_YEAR")
out_CHASSIS_NUM = SASDGetValue(gSaSc, rcode, "CHASSIS_NUM")
out_ENGINE_NUM = SASDGetValue(gSaSc, rcode, "ENGINE_NUM")
out_RENT_AMOUNT = SASDGetValue(gSaSc, rcode, "RENT_AMOUNT")
out_EXPENSE_AMOUNT = SASDGetValue(gSaSc, rcode, "EXPENSE_AMOUNT")
out_TOTAL_METER = SASDGetValue(gSaSc, rcode, "TOTAL_METER")

lngRowCount = SASDGetValue(gSaSc, rcode, ROW_COUNT)
ReDim pData(CONST_COL_COUNT - 1) As String

lng_ORG_CODE_SCODE = 1
lng_ORG_NAME = 1
lng_DOH_NO = 1
lng_EQ_TYPE_NAME = 1
lng_EQ_CAP_NAME = 1
lng_BUDGET_YEAR = 1
lng_CHASSIS_NUM = 1
lng_ENGINE_NUM = 1
lng_RENT_AMOUNT = 1
lng_EXPENSE_AMOUNT = 1
lng_TOTAL_METER = 1

For i = 1 To lngRowCount

   pData(CONST_ORG_NAME) = Format_OrgAddress(GetParam(out_ORG_CODE_SCODE, lng_ORG_CODE_SCODE, blnEOF), True)
   pData(CONST_ORG_NAME) = pData(CONST_ORG_NAME) & " : " & GetParam(out_ORG_NAME, lng_ORG_NAME, blnEOF)
   pData(CONST_DOH_NO) = GetParam(out_DOH_NO, lng_DOH_NO, blnEOF)
   pData(CONST_DOH_NO) = Format_Machine(pData(CONST_DOH_NO), True)
   pData(CONST_EQ_TYPE_NAME) = GetParam(out_EQ_TYPE_NAME, lng_EQ_TYPE_NAME, blnEOF)
   pData(CONST_EQ_TYPE_NAME) = pData(CONST_EQ_TYPE_NAME) & " " & GetParam(out_EQ_CAP_NAME, lng_EQ_CAP_NAME, blnEOF)
   'pData(CONST_EQ_CAP_NAME) = GetParam(out_EQ_CAP_NAME, lng_EQ_CAP_NAME, blnEOF)
   'pData(CONST_BUDGET_YEAR) = GetParam(out_BUDGET_YEAR, lng_BUDGET_YEAR, blnEOF)
   pData(CONST_CHASSIS_NUM) = GetParam(out_CHASSIS_NUM, lng_CHASSIS_NUM, blnEOF)
   pData(CONST_ENGINE_NUM) = GetParam(out_ENGINE_NUM, lng_ENGINE_NUM, blnEOF)
   pData(CONST_RENT_AMOUNT) = Format_Number(GetParam(out_RENT_AMOUNT, lng_RENT_AMOUNT, blnEOF), 2, True)
   pData(CONST_EXPENSE_AMOUNT) = Format_Number(GetParam(out_EXPENSE_AMOUNT, lng_EXPENSE_AMOUNT, blnEOF), 2, True)
   pData(CONST_TOTAL_METER) = Format_Number(GetParam(out_TOTAL_METER, lng_TOTAL_METER, blnEOF), 0, True)
   
   mCArray.Add pData
   DoEvents
Next

mCGridEx.Rebind
If blnFlagOverLimitRows Then
   'Call GetResMsg(0, GetMsg(Over_Limit_Data_Return, "[" & lngRowCount & " Record]" & vbNewLine), , vbInformation, MSG_TITLE_INFORMATION)
   Call ShowMsgOverLimitRows(gSaSc, lngRowCount)
End If
LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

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
