VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS833 
   Appearance      =   0  'Flat
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "สอบถามข้อมูลเครื่องจักรฯที่ขอจำหน่าย"
   ClientHeight    =   7050
   ClientLeft      =   2715
   ClientTop       =   2145
   ClientWidth     =   11865
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7050
   ScaleWidth      =   11865
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10290
      TabIndex        =   26
      Top             =   6570
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6570
      Left            =   45
      TabIndex        =   20
      Top             =   -45
      Width           =   11550
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการสืบค้น"
         Height          =   1740
         Left            =   180
         TabIndex        =   22
         Top             =   135
         Width           =   11220
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Index           =   0
            Left            =   6960
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   525
            Width           =   375
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   325
            Index           =   5
            Left            =   3495
            TabIndex        =   15
            TabStop         =   0   'False
            Top             =   1230
            Width           =   375
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   10000
            TabIndex        =   16
            Top             =   420
            Width           =   1095
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   345
            Index           =   4
            Left            =   6960
            TabIndex        =   12
            TabStop         =   0   'False
            Top             =   885
            Width           =   375
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   10000
            TabIndex        =   17
            Top             =   840
            Width           =   1095
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Index           =   3
            Left            =   2955
            TabIndex        =   9
            TabStop         =   0   'False
            Top             =   885
            Width           =   375
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Index           =   2
            Left            =   2955
            TabIndex        =   3
            TabStop         =   0   'False
            Top             =   525
            Width           =   375
         End
         Begin EMS.SmartTextBox txtDescAdderss 
            Height          =   315
            Left            =   3390
            TabIndex        =   4
            TabStop         =   0   'False
            Top             =   525
            Width           =   2490
            _ExtentX        =   4392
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
            Left            =   2235
            TabIndex        =   8
            Top             =   885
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
            Left            =   3390
            TabIndex        =   10
            TabStop         =   0   'False
            Top             =   885
            Width           =   2490
            _ExtentX        =   4392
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
            Left            =   2235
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
            Left            =   6225
            TabIndex        =   11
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
            Left            =   7380
            TabIndex        =   13
            TabStop         =   0   'False
            Top             =   900
            Width           =   2490
            _ExtentX        =   4392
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
            Left            =   2235
            TabIndex        =   2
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
         Begin MSMask.MaskEdBox MskMachine 
            Height          =   330
            Left            =   2235
            TabIndex        =   14
            Top             =   1260
            Width           =   1230
            _ExtentX        =   2170
            _ExtentY        =   582
            _Version        =   393216
            MaxLength       =   12
            Mask            =   "##-####-##-#"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtDescAddress2 
            Height          =   315
            Left            =   7380
            TabIndex        =   7
            TabStop         =   0   'False
            Top             =   525
            Width           =   2490
            _ExtentX        =   4392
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
            Left            =   6225
            TabIndex        =   5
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
         Begin EMS.SmartTextBox txtAddress_from 
            Height          =   315
            Left            =   2235
            TabIndex        =   1
            Top             =   540
            Visible         =   0   'False
            Width           =   690
            _ExtentX        =   1217
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
            Caption         =   "ถึง "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5970
            TabIndex        =   29
            Top             =   585
            Width           =   225
         End
         Begin VB.Label Label12 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเลขเครื่องจักรกล "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   585
            TabIndex        =   28
            Top             =   1335
            Width           =   1605
         End
         Begin VB.Label lblDescMachTypeTo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5970
            TabIndex        =   27
            Top             =   945
            Width           =   225
         End
         Begin VB.Label lblYear 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ประจำปีงบประมาณ "
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   840
            TabIndex        =   25
            Top             =   225
            Width           =   1350
         End
         Begin VB.Label lblDescMachTypeFrom 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสประเภทเครื่องจักรกล จาก"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   120
            TabIndex        =   24
            Top             =   945
            Width           =   2070
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ศูนย์เครื่องจักรกล จาก"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   615
            TabIndex        =   23
            Top             =   585
            Width           =   1575
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   5505
         Left            =   135
         TabIndex        =   21
         Top             =   990
         Width           =   11310
         Begin GridEX20.GridEX GridEX1 
            Height          =   4470
            Left            =   180
            TabIndex        =   18
            Top             =   960
            Width           =   10950
            _ExtentX        =   19315
            _ExtentY        =   7885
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
            FormatStyle(1)  =   "frmEMSS833.frx":0000
            FormatStyle(2)  =   "frmEMSS833.frx":015C
            FormatStyle(3)  =   "frmEMSS833.frx":020C
            FormatStyle(4)  =   "frmEMSS833.frx":02C0
            FormatStyle(5)  =   "frmEMSS833.frx":0398
            FormatStyle(6)  =   "frmEMSS833.frx":0450
            ImageCount      =   0
            PrinterProperties=   "frmEMSS833.frx":0530
         End
         Begin VB.Shape Shape1 
            BackColor       =   &H00E0E0E0&
            BackStyle       =   1  'Opaque
            BorderColor     =   &H00000000&
            FillColor       =   &H00F6CB8E&
            FillStyle       =   0  'Solid
            Height          =   4575
            Left            =   45
            Top             =   915
            Width           =   11220
         End
      End
   End
   Begin EMS.uEMSPrintSearch ctlPrintFile 
      Height          =   495
      Left            =   180
      TabIndex        =   19
      Top             =   6540
      Width           =   9765
      _ExtentX        =   17224
      _ExtentY        =   873
   End
End
Attribute VB_Name = "frmEMSS833"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS833"
Private Const SCREEN_ID = "EMSS833"
Private Const TITLE_NAME = "สืบค้นเครื่องจักรกลที่ควรจำหน่าย ตามรายงานครุภัณฑ์ ประจำปี"
Private Const mDebugMode = True
Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Private Const CONST_COL_COUNT = 7

Private Const CONST_COL_ORG = 0 'หน่วยงาน
Private Const CONST_DOH_NO = 1 'หมายเลขเครื่องจักร
Private Const CONST_EQUIP_NAME = 2  'ชื่อเครื่องจักรฯ
Private Const CONST_CHASSIS_NUM = 3 'หมายเลขคัชซีส์
Private Const CONST_ENGINE_NUM = 4 'หมายเลขเครื่องยนต์
Private Const CONST_EQ_IND_DESC = 5 'สภาพ
Private Const CONST_EQ_IND_DATE = 6 'วันที่ตรวจสภาพ

Private mEquipTypeFrom As Dictionary
Private mOrgFrom As Dictionary
Private mEquipTypeFromArray() As String
Private mOrgFromArray() As String
Private Const RENDER_OPT_ENG = 0
Private Const RENDER_OPT_ORG = 1

Public Property Get EquipTypeArray() As String()
    EquipTypeArray = mEquipTypeFromArray
End Property

Public Property Get OrgArray() As String()
    OrgArray = mOrgFromArray
End Property

Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearGrid
   Call ClearTextBox
   Call ClearMachine
   Call bSetUI(Initial)

   Set mEquipTypeFrom = New Dictionary
   ReDim mEquipTypeFromArray(0) As String
   Set mOrgFrom = New Dictionary
   ReDim mOrgFromArray(0) As String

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
      Call ShowPopUpOrg_Addresss(MskAddress2, txtDescAddress2, False)
      mLock.UnlockUI
      If MskAddress.enabled Then MskAddress.SetFocus
   ElseIf Index = 2 Then
      Call ShowPopUpOrg_Addresss(MskAddress, txtDescAdderss, True)
      mLock.UnlockUI
      If MskAddress.enabled Then MskAddress.SetFocus
   ElseIf Index = 3 Then
      Call ShowPopUpMachineType(txtTypeCodeFrom, txtDescMachTypeFrom, True) 'หารหัสประเภทเครื่องจักร
      mLock.UnlockUI
      If txtTypeCodeFrom.enabled Then txtTypeCodeFrom.SetFocus
   ElseIf Index = 4 Then
      Call ShowPopUpMachineType(txtTypeCodeTo, txtDescMachTypeTo, False) 'หารหัสประเภทเครื่องจักร
      mLock.UnlockUI
      If txtTypeCodeTo.enabled Then txtTypeCodeTo.SetFocus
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
   Dim frm As frmEMSS821
   Dim sMachine As String
   Set frm = New frmEMSS821
   frm.gCase = gconstCaseQUERY
   Load frm
   frm.show vbModal
   If frm.gConfirm Then
      sMachine = frm.gDOH_NO
      Unload frm
      mLock.UnlockUI
      MskMachine.Text = sMachine
      If MskMachine.enabled Then MskMachine.SetFocus
   Else
      Unload frm
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpMachine")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpMachine", gErrhandler.LastErrMsg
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
   If Not GetDefineAge Then GoTo BEFORE_EXIT
   If Not LoadData Then
      GoTo BEFORE_EXIT
   End If
   
   If mCArray.ItemCount > 0 Then
        Call bSetUI(Ready)
   Else
        Call bSetUI(Initial)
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
      pCondition = pCondition & separateChar & " ถึง" & ":" & MskAddress2.Text & " " & txtDescAddress2.Text
      separateChar = ","
   End If

   If Len(Trim$(txtDescAdderss.Text)) = 0 And Len(Trim$(txtDescAddress2.Text)) = 0 And UBound(mOrgFromArray) > 0 Then
      pCondition = pCondition & separateChar & lblOrg.Caption & ":" & txtAddress_from.Text
      separateChar = ","
   End If

   If Len(Trim$(txtDescMachTypeFrom.Text)) > 0 Then
      pCondition = pCondition & separateChar & lblDescMachTypeFrom.Caption & ":" & txtTypeCodeFrom.Text & " " & txtDescMachTypeFrom.Text
      separateChar = ","
   End If

   If Len(Trim$(txtDescMachTypeTo.Text)) > 0 Then
      pCondition = pCondition & " " & lblDescMachTypeTo.Caption & " " & txtTypeCodeTo.Text & " " & txtDescMachTypeTo.Text
   End If

   If Len(Trim$(txtDescMachTypeFrom.Text)) = 0 And Len(Trim$(txtDescMachTypeTo.Text)) = 0 And UBound(mEquipTypeFromArray) > 0 Then
      pCondition = pCondition & separateChar & lblDescMachTypeFrom.Caption & ":" & txtTypeCodeFrom.Text
      separateChar = ","
   End If

   ctlPrintFile.ReportCondition = pCondition

   ctlPrintFile.UseDefault = True
   ctlPrintFile.HeaderFormat = "^18|^12|^18|^12|^12|^12|^12;"
   ctlPrintFile.DataFormat = "<18|^12|<18|<12|<12|<12|^12;"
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

   Set mEquipTypeFrom = New Dictionary
   ReDim mEquipTypeFromArray(0) As String
   Set mOrgFrom = New Dictionary
   ReDim mOrgFromArray(0) As String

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

   mEquipTypeFromArray = Split("")
   mOrgFromArray = Split("")

   Call InitForm_Style(Me, True, True, False)
   Call InitialGrid
   Call bSetUI(Initial)
   Call ClearMachine
   ctlPrintFile.ReportName = TITLE_NAME
   ctlPrintFile.SCREEN_NO = SCREEN_ID
   Shape1.FillColor = COLOR_TAB_PANEL

   MskAddress.Text = Format_OrgAddress(gUser.ORG_FULLCODE)
   If mOrgFrom Is Nothing Then Set mOrgFrom = New Dictionary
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
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกล", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อเครื่องจักรกล", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขคัชซีส์", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องยนต์", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สภาพ", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ตรวจสภาพ", 2, jgexAlignCenter)

   m_TotalWidth = 12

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
   Dim ErrCode As Long
   Dim i As Long

   ValidateData = False

   If Not Validate_Year(txtYear, True) Then
      mLock.UnlockUI
      If txtYear.enabled Then txtYear.SetFocus
      GoTo BEFORE_EXIT
   End If

   If UBound(mOrgFromArray) > 0 Then
      i = 0

      For i = LBound(mOrgFromArray) To UBound(mOrgFromArray)
         Dim orgFrom As String
         orgFrom = mOrgFromArray(i)

         If Not Validate_MskOrgAddressS(orgFrom, True, "รหัสศูนย์เครื่องจักรกล จาก") Then
            mLock.UnlockUI
            If MskAddress.enabled Then MskAddress.SetFocus
            GoTo BEFORE_EXIT
            Exit For
         End If
      Next i
   Else
      If MskAddress.Text <> gConstOrgAddressFormat Then
         Call SplitOrg_Code(MskAddress.Text, sOrgCode, sOrgSubCode)
         MskAddress.Text = sOrgCode & "-" & sOrgSubCode
         If Not Validate_MskOrgAddress(MskAddress, True, "หน่วยงาน") Then
            mLock.UnlockUI
            If MskAddress.enabled Then MskAddress.SetFocus
            GoTo BEFORE_EXIT
         Else
            If Not GetOrg_ID(MskAddress, "รหัสศูนย์เครื่องจักรกล จาก", txtDescAdderss) Then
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
         If Not Validate_MskOrgAddress(MskAddress2, True, "ศูนย์เครื่องจักรกล ถึง") Then
            mLock.UnlockUI
            If MskAddress2.enabled Then MskAddress2.SetFocus
            GoTo BEFORE_EXIT
         Else
            If Not GetOrg_ID(MskAddress2, "ศูนย์เครื่องจักรกล จาก", txtDescAddress2) Then
               mLock.UnlockUI
               If MskAddress2.enabled Then MskAddress2.SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
      End If

      If Not CheckOrgFromTo(MskAddress.Text, MskAddress2.Text, "ศูนย์เครื่องจักรกล จาก", "ศูนย์เครื่องจักรกล ถึง") Then
         Me.enabled = True
         If MskAddress2.enabled Then MskAddress2.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

''############################## รหัสประเภทเครื่องจักรกล ########################################
   If Trim$(txtTypeCodeFrom.Text) = "" And Trim$(txtTypeCodeTo.Text) = "" Then GoTo STEP_MACHINE

   sMsg = "รหัสประเภทเครื่องจักรกล จาก"
   If UBound(mEquipTypeFromArray) > 0 Then
       i = 0
      
      For i = LBound(mEquipTypeFromArray) To UBound(mEquipTypeFromArray)
         Dim equipTypeFrom As String
         equipTypeFrom = mEquipTypeFromArray(i)

         If Not validateEquipTypeCodes(equipTypeFrom, sMsg) Then
            mLock.UnlockUI
            If txtTypeCodeFrom.enabled Then txtTypeCodeFrom.SetFocus
            GoTo BEFORE_EXIT
            Exit For
         End If
      Next i
   Else
      If Not Validate_EQ_TypeCode(txtTypeCodeFrom, txtDescMachTypeFrom, sMsg) Then
         mLock.UnlockUI
         If txtTypeCodeFrom.enabled Then txtTypeCodeFrom.SetFocus
         GoTo BEFORE_EXIT
      End If

      sMsg = "รหัสประเภทเครื่องจักรกล ถึง"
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
         Call GetResMsg(0, "ข้อมูลไม่ถูกต้องรหัสประเภทเครื่องจักรกล จาก มากกว่า ถึง", , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtTypeCodeFrom.enabled Then txtTypeCodeFrom.SetFocus
         GoTo BEFORE_EXIT
      End If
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

Public Function Validate_MskOrgAddressS(ByVal orgFullCode As String, Optional isRequired As Boolean = True, Optional ByVal pCaption1 = "", Optional ByVal pCaption2 = "") As Boolean
On Error GoTo ErrHandle
   Dim isCodeEQFormat As Boolean
   Validate_MskOrgAddressS = False

   isCodeEQFormat = orgFullCode = gConstOrgAddressFormat

   If isCodeEQFormat Then
      If isRequired Then
         Call GetResMsg(0, GetMsg(Missing_Data, pCaption1), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      Else
         Validate_MskOrgAddressS = True
         GoTo BEFORE_EXIT
      End If
   End If

   If Len(Replace(Replace(orgFullCode, "-", ""), "_", "")) < 5 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, pCaption1, pCaption2), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   Else
      Validate_MskOrgAddressS = True
   End If

BEFORE_EXIT:
    Exit Function
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "Validate_MskOrgAddress")
    Err.Raise gErrhandler.LastErrNo, "Validate_MskOrgAddress", gErrhandler.LastErrMsg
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

Private Function validateEquipTypeCodes(ByVal pEquipTypeId As String, ByRef pDetail As String) As Boolean
On Error GoTo ErrHandle

   validateEquipTypeCodes = False
   If Trim$(pEquipTypeId) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, pDetail, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If

    If Not IsNumeric(Trim$(pEquipTypeId)) Or Len(Trim$(pEquipTypeId)) <> 2 Then
        Call GetResMsg(0, GetMsg(Invalid_Data, pDetail, , "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
        GoTo BEFORE_EXIT
    End If
   
   validateEquipTypeCodes = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "validateEquipTypeCodes")
   Err.Raise gErrhandler.LastErrNo, "validateEquipTypeCodes", gErrhandler.LastErrMsg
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
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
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

Private Sub ShowPopUpOrg_Addresss(mskAd As MaskEdBox, DescAdderss As SmartTextBox, bFrom As Boolean)
On Error GoTo ErrHandle
   Dim sOrgCode As String
   Dim sOrgSubCode As String
   If bFrom Then
      Dim frmFrom As frmEMSS815_1
      Set frmFrom = New frmEMSS815_1

      frmFrom.gAMPHUR_LEVEL = "Y"
      frmFrom.gService_Type = gUser.Org_Level
      frmFrom.gService_Option = gOrgIntType.Internal
      frmFrom.gWITH_IN_ORG_LOGIN = FLAG_N
      frmFrom.gINCLUDE_SUB_ORG = FLAG_Y
      frmFrom.gCase = gConstCaseE8_EMSS805
      frmFrom.gSCREEN_ID = "EMSS815_1"
      frmFrom.gTITLE_NAME = "ค้นหาหน่วยงาน"
      frmFrom.selectedCode = mOrgFrom
      frmFrom.show vbModal
      If Not frmFrom.SelectCancel Then
         Call ClearGrid
         Set mOrgFrom = frmFrom.selectedCode
         mOrgFromArray = frmFrom.selectedCodeArray
         
         Call renderTxtId(mOrgFrom, RENDER_OPT_ORG)
         
'         sOrgCode = frmFrom.gORG_CODE
'         sOrgSubcode = frmFrom.gORG_SUBCODE
'         sOrgCode = sOrgCode & "-" & sOrgSubcode
'         mskAd.Text = sOrgCode
'         mskAd.tag = frmFrom.gORG_ID
         
         DescAdderss.Text = frmFrom.gOrg_Name
         mLock.UnlockUI
         'If mskAd.enabled Then mskAd.SetFocus
      End If

      Unload frmFrom
   Else
      Dim frmTo As frmEMSS815
      Set frmTo = New frmEMSS815
   
      frmTo.gAMPHUR_LEVEL = "Y"
      frmTo.gService_Type = gUser.Org_Level
      frmTo.gService_Option = gOrgIntType.Internal
      frmTo.gWITH_IN_ORG_LOGIN = FLAG_N
      frmTo.gINCLUDE_SUB_ORG = FLAG_Y
      frmTo.gCase = gConstCaseE8_EMSS805
      frmTo.gSCREEN_ID = "EMSS815"
      frmTo.gTITLE_NAME = "ค้นหาหน่วยงาน"
      frmTo.show vbModal
      If Not frmTo.SelectCancel Then
         sOrgCode = frmTo.gORG_CODE
         sOrgCode = sOrgCode & "-" & frmTo.gORG_SUBCODE
         mskAd.Text = sOrgCode
         mskAd.tag = frmTo.gORG_ID
         DescAdderss.Text = frmTo.gOrg_Name
         mLock.UnlockUI
         If mskAd.enabled Then mskAd.SetFocus
      End If
   
      Unload frmTo
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOrg_Addresss")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
End Sub

Private Sub ShowPopUpMachineType(typeCode As SmartTextBox, typeDesc As SmartTextBox, bFrom As Boolean)
On Error GoTo ErrHandle
   Dim t As SmartTextBox
   Set t = typeCode
   If bFrom Then
      Dim frmFrom As frmEMSS814_1 'ค้นรหัสประเภท
      Set frmFrom = New frmEMSS814_1
      frmFrom.gCase = gConstCaseTYPE_MACHINE
      frmFrom.gSCREEN_ID = "EMSS814_1"
      frmFrom.gTITLE_NAME = "ค้นหารหัสเครื่องจักรกล"
      frmFrom.selectedCode = mEquipTypeFrom
      Load frmFrom
      If frmFrom.gLoadForm Then
         frmFrom.show vbModal
         If frmFrom.gConfirm Then
            Call ClearGrid
            Set mEquipTypeFrom = frmFrom.selectedCode
            mEquipTypeFromArray = frmFrom.selectedCodeArray
            Call renderTxtId(mEquipTypeFrom, RENDER_OPT_ENG)
            
            'typeCode.Text = frmFrom.gEQ_TYPE_CODE
            typeDesc.Text = frmFrom.gEQ_TYPE_NAME
         End If
      End If

      Unload frmFrom
   Else
      Dim frmTo As frmEMSS814 'ค้นรหัสประเภท
      Set frmTo = New frmEMSS814
      frmTo.gCase = gConstCaseTYPE_MACHINE
      frmTo.gSCREEN_ID = "EMSS814_1"
      frmTo.gTITLE_NAME = "ค้นหารหัสเครื่องจักรกล"
      Load frmTo
      If frmTo.gLoadForm Then
         frmTo.show vbModal
         If frmTo.gConfirm Then
            typeCode.Text = frmTo.gEQ_TYPE_CODE
            typeDesc.Text = frmTo.gEQ_TYPE_NAME
         End If
      End If
      Unload frmTo
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpMachineType")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpMachineType", gErrhandler.LastErrMsg
End Sub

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
   If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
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

Private Sub ClearTextBox()
On Error GoTo ErrHandle
   Dim obj As control

   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
   Next

   Call renderSingleIdEquipType_From("")
   Call renderSingleIdOrg_From("")
   MskAddress.Text = gConstOrgAddressFormat
   MskAddress2.Text = gConstOrgAddressFormat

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
   Dim in_SERVICE_OPTION As String
   Dim in_DOC_NO As String
   Dim in_BUDGET_YEAR As String
   Dim in_ORG_FROM As String
   Dim in_ORG_TO As String
   Dim in_ORG_CODE_LT As String
   Dim in_EQ_TYPE_CODE_FROM As String
   Dim in_EQ_TYPE_CODE_TO As String
   Dim in_EQ_TYPE_CODE_LT As String
   Dim in_FLAG_EXCEED As String
   Dim in_DOH_NO As String
   Dim out_ORG_CODE_SCODE As String
   Dim out_ORG_NAME As String
   Dim out_DOH_NO As String
   Dim out_EQUIP_NAME As String
   Dim out_CHASSIS_NUM As String
   Dim out_ENGINE_NUM As String
   Dim out_EQ_IND_DESC As String
   Dim out_EQ_IND_DATE As String

   Dim lng_ORG_ID As Long
   Dim lng_ORG_NAME As Long
   Dim lng_DOH_NO As Long
   Dim lng_EQUIP_NAME As Long
   Dim lng_CHASSIS_NUM As Long
   Dim lng_ENGINE_NUM As Long
   Dim lng_EQ_IND_DESC As Long
   Dim lng_EQ_IND_DATE As Long

   Dim mServiceName As String
   Dim blnEOF As Boolean
   Dim sSplit As Variant
   Dim blnFlagOverLimitRows As Boolean

   LoadData = False
   mCArray.Clear

   in_SERVICE_OPTION = "1"
   in_BUDGET_YEAR = Trim$(txtYear.Text)
   in_BUDGET_YEAR = (val(in_BUDGET_YEAR) - 1) & ""

   If UBound(mOrgFromArray) > 0 Then
      in_ORG_FROM = ""
      in_ORG_TO = ""
      in_ORG_CODE_LT = Replace$(Join(mOrgFromArray, "|"), "-", "")
   Else
      If MskAddress.Text <> gConstOrgAddressFormat And MskAddress.Text <> "" Then
         in_ORG_FROM = Replace$(Trim$(MskAddress.Text), "-", "")
      End If
      If MskAddress2.Text <> gConstOrgAddressFormat And MskAddress2.Text <> "" Then
         in_ORG_TO = Replace$(Trim$(MskAddress2.Text), "-", "")
      End If
      in_ORG_CODE_LT = ""
   End If

'   If Trim$(txtTypeCodeFrom.Text) <> "" Then
'      in_EQ_TYPE_CODE_FROM = Trim$(txtTypeCodeFrom.Text)
'      in_EQ_TYPE_CODE_TO = Trim$(txtTypeCodeTo.Text)
'   End If
   
   If UBound(mEquipTypeFromArray) > 0 Then
      in_EQ_TYPE_CODE_FROM = ""
      in_EQ_TYPE_CODE_TO = ""
      in_EQ_TYPE_CODE_LT = Join(mEquipTypeFromArray, "|")
   Else
      in_EQ_TYPE_CODE_FROM = Trim$(txtTypeCodeFrom.Text)
      in_EQ_TYPE_CODE_TO = Trim$(txtTypeCodeTo.Text)
      in_EQ_TYPE_CODE_LT = ""
   End If
   in_DOH_NO = Replace$(Format_Machine(MskMachine.Text, False), "_", "")

   pSASD = gSaSc.SASDAlloc
   If Not modUtil.SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", in_BUDGET_YEAR) Then GoTo BEFORE_EXIT
   If in_ORG_TO <> "" Then
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_CODE_TO", in_ORG_TO) Then GoTo BEFORE_EXIT
   End If
   
   If in_ORG_FROM <> "" Then
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_CODE_FROM", in_ORG_FROM) Then GoTo BEFORE_EXIT
      If in_ORG_TO = "" Then
         If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_CODE_TO", in_ORG_FROM) Then GoTo BEFORE_EXIT
      End If
   End If
   
   If in_ORG_CODE_LT <> "" Then
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_CODE_LT", in_ORG_CODE_LT) Then GoTo BEFORE_EXIT
   End If

   If in_EQ_TYPE_CODE_FROM <> "" And in_EQ_TYPE_CODE_TO <> "" Then
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_FROM", in_EQ_TYPE_CODE_FROM) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_TO", in_EQ_TYPE_CODE_TO) Then GoTo BEFORE_EXIT
   End If

   If in_EQ_TYPE_CODE_LT <> "" Then
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_LT", in_EQ_TYPE_CODE_LT) Then GoTo BEFORE_EXIT
   End If

   If in_FLAG_EXCEED <> "" Then
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "FLAG_EXCEED", in_FLAG_EXCEED) Then GoTo BEFORE_EXIT
   End If

   If in_DOH_NO <> "" Then
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "DOH_NO", in_DOH_NO) Then GoTo BEFORE_EXIT
   End If

   If Not modUtil.SASDAddVar(gSaSc, pSASD, "AUDIT_TYPE", "Y") Then GoTo BEFORE_EXIT

   mServiceName = "E8_SrhEquipAudit"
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
   out_EQUIP_NAME = SASDGetValue(gSaSc, rcode, "EQUIP_NAME")
   out_CHASSIS_NUM = SASDGetValue(gSaSc, rcode, "CHASSIS_NUM")
   out_ENGINE_NUM = SASDGetValue(gSaSc, rcode, "ENGINE_NUM")
   out_EQ_IND_DESC = SASDGetValue(gSaSc, rcode, "EQ_IND_DESC")
   out_EQ_IND_DATE = SASDGetValue(gSaSc, rcode, "EQ_IND_DATE")

   lngRowCount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))
   ReDim pData(CONST_COL_COUNT - 1) As String

   lng_ORG_ID = 1: lng_ORG_NAME = 1
   lng_DOH_NO = 1: lng_EQUIP_NAME = 1
   lng_CHASSIS_NUM = 1: lng_ENGINE_NUM = 1
   lng_EQ_IND_DESC = 1: lng_EQ_IND_DATE = 1
   For i = 1 To lngRowCount
      pData(CONST_COL_ORG) = Format_OrgAddress(Trim$(GetParam(out_ORG_CODE_SCODE, lng_ORG_ID, blnEOF)), True)
      pData(CONST_COL_ORG) = pData(CONST_COL_ORG) & " : " & Trim$(GetParam(out_ORG_NAME, lng_ORG_NAME, blnEOF))
      pData(CONST_DOH_NO) = Trim$(GetParam(out_DOH_NO, lng_DOH_NO, blnEOF))
      pData(CONST_DOH_NO) = IIf(pData(CONST_DOH_NO) <> "", Format_Machine(pData(CONST_DOH_NO), True), pData(CONST_DOH_NO))
      pData(CONST_EQUIP_NAME) = Trim$(GetParam(out_EQUIP_NAME, lng_EQUIP_NAME, blnEOF))
      pData(CONST_CHASSIS_NUM) = Trim$(GetParam(out_CHASSIS_NUM, lng_CHASSIS_NUM, blnEOF))
      pData(CONST_ENGINE_NUM) = Trim$(GetParam(out_ENGINE_NUM, lng_ENGINE_NUM, blnEOF))
      pData(CONST_EQ_IND_DESC) = Trim$(GetParam(out_EQ_IND_DESC, lng_EQ_IND_DESC, blnEOF))
      pData(CONST_EQ_IND_DATE) = Trim$(GetParam(out_EQ_IND_DATE, lng_EQ_IND_DATE, blnEOF))
      pData(CONST_EQ_IND_DATE) = ThaiDate(pData(CONST_EQ_IND_DATE), True)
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

Private Sub renderSingleIdEquipType_From(ByVal textToDisplay As String)
On Error GoTo ErrHandle

   Const txtTypeCode_From_WIDTH As Long = 690
   Const txtTypeCode_From_LEFT As Long = 2235
   Const txtTypeCode_From_cmdFind_in_GAP = 30
   Const txtTypeCode_From_MAXLENGTH = 2

   txtTypeCodeFrom.Width = txtTypeCode_From_WIDTH
   txtTypeCodeFrom.maxLength = txtTypeCode_From_MAXLENGTH
   txtTypeCodeFrom.alignment = vbCenter
   cmdFind(3).left = txtTypeCode_From_LEFT + txtTypeCode_From_WIDTH + txtTypeCode_From_cmdFind_in_GAP

   txtTypeCodeFrom.enabled = True
   txtDescMachTypeFrom.Visible = True

   lblDescMachTypeTo.Visible = True
   txtTypeCodeTo.Visible = True
   cmdFind(4).Visible = True
   txtDescMachTypeTo.Visible = True

   txtTypeCodeFrom.Text = textToDisplay

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "renderSingleIdEquipType_From")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub renderMultiIdsEquipType_From(ByVal textToDisplay As String)
On Error GoTo ErrHandle

   Const txtTypeCode_From_WIDTH As Long = 7225
   Const txtTypeCode_From_LEFT As Long = 2235
   Const txtTypeCode_From_cmdFind_in_GAP = 30
   Const txtTypeCode_From_MAXLENGTH = 108

   txtTypeCodeFrom.Width = txtTypeCode_From_WIDTH
   txtTypeCodeFrom.maxLength = txtTypeCode_From_MAXLENGTH + 3
   txtTypeCodeFrom.alignment = vbLeftJustify
   cmdFind(3).left = txtTypeCode_From_LEFT + txtTypeCode_From_WIDTH + txtTypeCode_From_cmdFind_in_GAP

   txtTypeCodeFrom.enabled = False
   txtDescMachTypeFrom.Visible = False
   lblDescMachTypeTo.Visible = False
   txtTypeCodeTo.Visible = False
   txtTypeCodeTo.Text = ""
   cmdFind(4).Visible = False
   txtDescMachTypeTo.Visible = False
   txtDescMachTypeTo.Text = ""

   If Len(textToDisplay) > txtTypeCode_From_MAXLENGTH Then
      txtTypeCodeFrom.Text = Mid$(textToDisplay, 1, txtTypeCode_From_MAXLENGTH) & "..."
   Else
      txtTypeCodeFrom.Text = textToDisplay
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "renderMultiIdsEquipType_From")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub defaultOrg_From(withKeyDownEvent As Boolean)
On Error GoTo ErrHandle
   Dim lockAfter As Boolean
   Call renderSingleIdOrg_From(Format_OrgAddress(gUser.ORG_FULLCODE))
   
   If withKeyDownEvent Then
        lockAfter = Not mLock.LockUI
        mLock.UnlockUI
        Call MskAddress_KeyDown(13, 0)
        If lockAfter Then mLock.LockUI
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "defaultOrg_From")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub renderSingleIdOrg_From(ByVal textToDisplay As String)
On Error GoTo ErrHandle
   Const mskOrg_From_WIDTH As Long = 690
   Const mskOrg_From_LEFT As Long = 2235
   Const mskOrg_From_cmdFind_in_GAP = 30
   Const mskOrg_From_MAXLENGTH = 6

   MskAddress.Width = mskOrg_From_WIDTH
   MskAddress.maxLength = mskOrg_From_MAXLENGTH
   txtAddress_from.alignment = vbCenter
   cmdFind(2).left = mskOrg_From_LEFT + mskOrg_From_WIDTH + mskOrg_From_cmdFind_in_GAP
   
   MskAddress.Visible = True
   MskAddress.enabled = True
   txtDescAdderss.Visible = True
   Label1.Visible = True
   MskAddress2.Visible = True
   MskAddress2.enabled = True
   cmdFind(0).Visible = True
   txtDescAddress2.Visible = True
   
   txtAddress_from.Visible = False
   txtAddress_from.enabled = False
   txtAddress_from.Text = ""
   If textToDisplay <> "" Then
'      sOrgCode = frmFrom.gORG_CODE
'      sOrgSubcode = frmFrom.gORG_SUBCODE
'      sOrgCode = sOrgCode & "-" & sOrgSubcode
'      mskAd.Text = sOrgCode
'      mskAd.tag = frmFrom.gORG_ID
   
      MskAddress.Text = textToDisplay
   Else
      'Call defaultOrg_From(True)
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "renderSingleIdOrg_From")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub renderMultiIdsOrg_From(ByVal textToDisplay As String)
On Error GoTo ErrHandle

   Const mskOrg_From_WIDTH As Long = 7225
   Const mskOrg_From_LEFT As Long = 2235
   Const mskOrg_From_cmdFind_in_GAP = 30
   Const mskOrg_From_MAXLENGTH = 96

   txtAddress_from.Width = mskOrg_From_WIDTH
   txtAddress_from.maxLength = mskOrg_From_MAXLENGTH + 3
   txtAddress_from.alignment = vbLeftJustify
   cmdFind(2).left = mskOrg_From_LEFT + mskOrg_From_WIDTH + mskOrg_From_cmdFind_in_GAP

   txtAddress_from.Visible = True
   txtAddress_from.enabled = False
   MskAddress.Text = gConstOrgFormat
   MskAddress.Visible = False
   MskAddress.enabled = False
   txtDescAdderss.Visible = False
   Label1.Visible = False
   MskAddress2.Visible = False
   MskAddress2.enabled = False
   MskAddress2.Text = gConstOrgFormat
   cmdFind(0).Visible = False
   txtDescAddress2.Visible = False
   txtDescAddress2.Text = ""

   If Len(textToDisplay) > mskOrg_From_MAXLENGTH Then
      txtAddress_from.Text = Mid$(textToDisplay, 1, mskOrg_From_MAXLENGTH) & "..."
   Else
      txtAddress_from.Text = textToDisplay
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "renderMultiIdsOrg_From")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function dictionaryToArray(ByRef dict As Dictionary) As String()
On Error GoTo ErrHandle
   Dim i As Long
   Dim res() As String
   ReDim res(0 To dict.count - 1) As String

   For i = 0 To dict.count - 1
      res(i) = CStr(dict.Item(dict.keys(i)))
   Next

   dictionaryToArray = res

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "dictionaryToArray")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Function renderIds(dict As Dictionary) As String
On Error GoTo ErrHandle
   Dim ids As String
   Dim i As Long
   Dim idArr() As String

   If (Not dict Is Nothing) And dict.count > 0 Then
      idArr = dictionaryToArray(dict)
      Call modSort.Sort(idArr, LBound(idArr), UBound(idArr))
      ids = ""
      For i = 0 To UBound(idArr)
         ids = ids & idArr(i)
         If i <> UBound(idArr) Then
            ids = ids & ", "
         End If
      Next

      renderIds = ids
   Else
      renderIds = ""
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "dictionaryToArray")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Sub renderEquipType(dict As Dictionary)
On Error GoTo ErrHandle
   Dim ids As String
   ids = renderIds(dict)

   If dict.count > 1 Then
      Call renderMultiIdsEquipType_From(ids)
   Else
      Call renderSingleIdEquipType_From(ids)
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "renderEquipType")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub renderORG(dict As Dictionary)
On Error GoTo ErrHandle
    Dim ids As String
    ids = renderIds(dict)
    
    If dict.count > 1 Then
        Call renderMultiIdsOrg_From(ids)
    Else
        Call renderSingleIdOrg_From(ids)
    End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "renderORG")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub renderTxtId(keys As Dictionary, render_opt As Long)
On Error GoTo ErrHandle
    
    Select Case (render_opt)
    Case RENDER_OPT_ENG
        Call renderEquipType(keys)
    Case RENDER_OPT_ORG
        Call renderORG(keys)
    End Select
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "renderTxtId")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
