VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS835 
   Appearance      =   0  'Flat
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "สอบถามข้อมูลเครื่องจักรฯที่ขอจำหน่าย"
   ClientHeight    =   7245
   ClientLeft      =   1740
   ClientTop       =   2355
   ClientWidth     =   11985
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7245
   ScaleWidth      =   11985
   ShowInTaskbar   =   0   'False
   Begin VB.Frame fraButtom 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "Frame4"
      Height          =   570
      Left            =   45
      TabIndex        =   17
      Top             =   6555
      Width           =   11565
      Begin VB.CommandButton cmdExit 
         Caption         =   "ออก"
         Height          =   375
         Left            =   10140
         TabIndex        =   18
         Top             =   45
         Width           =   1335
      End
      Begin EMS.uEMSPrintSearch ctlPrintFile 
         Height          =   495
         Left            =   120
         TabIndex        =   15
         Top             =   30
         Width           =   9765
         _ExtentX        =   17224
         _ExtentY        =   873
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6570
      Left            =   45
      TabIndex        =   16
      Top             =   -45
      Width           =   11550
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการสืบค้น"
         Height          =   1400
         Left            =   100
         TabIndex        =   19
         Top             =   160
         Width           =   11340
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Index           =   0
            Left            =   6720
            TabIndex        =   5
            TabStop         =   0   'False
            Top             =   600
            Width           =   375
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Index           =   4
            Left            =   6720
            TabIndex        =   11
            TabStop         =   0   'False
            Top             =   960
            Width           =   375
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   9960
            TabIndex        =   13
            Top             =   240
            Width           =   1185
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   9960
            TabIndex        =   14
            Top             =   690
            Width           =   1185
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Index           =   3
            Left            =   2670
            TabIndex        =   8
            TabStop         =   0   'False
            Top             =   960
            Width           =   375
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Index           =   2
            Left            =   2670
            TabIndex        =   2
            TabStop         =   0   'False
            Top             =   600
            Width           =   375
         End
         Begin EMS.SmartTextBox txtDescAdderss 
            Height          =   315
            Left            =   3060
            TabIndex        =   3
            TabStop         =   0   'False
            Top             =   600
            Width           =   2600
            _ExtentX        =   4577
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
            Left            =   1950
            TabIndex        =   7
            Top             =   960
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
            Left            =   3060
            TabIndex        =   9
            TabStop         =   0   'False
            Top             =   960
            Width           =   2600
            _ExtentX        =   4577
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
            Left            =   1950
            TabIndex        =   0
            Top             =   240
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
            Left            =   6000
            TabIndex        =   10
            Top             =   960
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
            Left            =   7120
            TabIndex        =   12
            TabStop         =   0   'False
            Top             =   960
            Width           =   2600
            _ExtentX        =   4577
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
            Left            =   1950
            TabIndex        =   1
            Top             =   600
            Width           =   690
            _ExtentX        =   1217
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtDescAdderss2 
            Height          =   315
            Left            =   7120
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   600
            Width           =   2600
            _ExtentX        =   4577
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
            Left            =   6000
            TabIndex        =   4
            Top             =   600
            Width           =   690
            _ExtentX        =   1217
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5740
            TabIndex        =   24
            Top             =   660
            Width           =   180
         End
         Begin VB.Label lblDescMachTypeto 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5740
            TabIndex        =   23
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
            Left            =   585
            TabIndex        =   22
            Top             =   300
            Width           =   1305
         End
         Begin VB.Label lblDescMachTypeFrom 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ประเภทพัสดุ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1020
            TabIndex        =   21
            Top             =   1020
            Width           =   870
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ศูนย์เครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   630
            TabIndex        =   20
            Top             =   660
            Width           =   1260
         End
      End
      Begin GridEX20.GridEX GridEX1 
         Height          =   4880
         Left            =   100
         TabIndex        =   25
         Top             =   1590
         Width           =   11340
         _ExtentX        =   20003
         _ExtentY        =   8599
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
         FormatStyle(1)  =   "frmEMSS835.frx":0000
         FormatStyle(2)  =   "frmEMSS835.frx":015C
         FormatStyle(3)  =   "frmEMSS835.frx":020C
         FormatStyle(4)  =   "frmEMSS835.frx":02C0
         FormatStyle(5)  =   "frmEMSS835.frx":0398
         FormatStyle(6)  =   "frmEMSS835.frx":0450
         ImageCount      =   0
         PrinterProperties=   "frmEMSS835.frx":0530
      End
   End
End
Attribute VB_Name = "frmEMSS835"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS835"
Private Const SCREEN_ID = "EMSS835"
Private Const TITLE_NAME = "สืบค้นข้อมูลบัญชีวัสดุเครื่องจักรกล  ที่ควรจำหน่าย (จน.5) "
Private mCArray As CgrdArray
Private mCGridEx As CGridEX
Dim mavarData() As Variant
Dim mRowCount As Long
Const CONST_COL_COUNT = 12
'Const CONST_ORG_CODE_SCODE = 0  'หน่วยงาน
Const CONST_ORG_NAME = 0         'หน่วยงาน
Const CONST_make_code = 1        'ยี่ห้อ
Const CONST_MAKE_NAME = 2        'ชื่อยี่ห้อ
'Const CONST_PART_CODE = 0
Const CONST_PART_NAME = 3        'พัสดุ
Const CONST_QUANTITY = 4         'จำนวน
Const CONST_UNIT_PRICE = 5       'ราคาต่อหน่วย
Const CONST_SUM_PRICE = 6        'ราคารวม
Const CONST_DOC_NO = 7           'เลขที่
Const CONST_DOC_DATE = 8
Const CONST_JN6_DOC_DATE = 9
Const CONST_OPINION_REMARK = 10
Const CONST_JN5_REMARK = 11       'หมายเหตุ

Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClearGrid
   Call ClearTextBox
   ctlPrintFile.ClearField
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
      Call ShowPopUpPartType(txtTypeCodeFrom, txtDescMachTypeFrom) 'หารหัสประเภทเครื่องจักร
   ElseIf Index = 4 Then
      Call ShowPopUpPartType(txtTypeCodeTo, txtDescMachTypeTo) 'หารหัสประเภทเครื่องจักร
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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

If Not ValidateData Then GoTo BEFORE_EXIT
If Not LoadData Then
   ctlPrintFile.enabled = False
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
      If Len(Trim$(txtDescAdderss2.Text)) > 0 Then
         pCondition = pCondition & " ถึง :" & MskAddress2.Text & " " & txtDescAdderss2.Text
      End If
      separateChar = ","
   End If
   If Len(Trim$(txtDescMachTypeFrom.Text)) > 0 Then
      pCondition = pCondition & separateChar & lblDescMachTypeFrom.Caption & ":" & txtTypeCodeFrom.Text & " " & txtDescMachTypeFrom.Text
      If Len(Trim$(txtDescMachTypeTo.Text)) > 0 Then
         pCondition = pCondition & " ถึง :" & txtTypeCodeTo.Text & " " & txtDescMachTypeTo.Text
      End If
      separateChar = ","
   End If
   If Len(Trim$(txtDescMachTypeTo.Text)) > 0 Then
      pCondition = pCondition & " " & lblDescMachTypeto.Caption & " " & txtTypeCodeTo.Text & " " & txtDescMachTypeTo.Text
   End If
   
   ctlPrintFile.ReportCondition = pCondition
   ctlPrintFile.UseDefault = True
   ctlPrintFile.HeaderFormat = "^175|^70|^105|^105|^55|^70|^70|^70|^70|^70|^70|^70;"
   ctlPrintFile.DataFormat = "  <175|<70|<105|<105|>55|>70|>70|^70|^70|<70|^70|<70;"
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
Dim i As Long
Dim j As Long
Dim nRows As Long

'GridEX1.เครื่องตัดหญ้าแบบสะพาย
Dim colNew As JSColumn

Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Call Grid_Init_Default(GridEX1, False, True, True)
m_TotalWidth = 13
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกล", 3, jgexEditNone)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยี่ห้อ", 1, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อยี่ห้อ", 2, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "พัสดุ", 2, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาต่อหน่วย", 2, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคารวม", 2, jgexAlignRight)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ จน.5", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ จน.5", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ จน.6", 2, jgexAlignCenter)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ความเห็นคณะกรรมการ", 2, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุ", 2, jgexAlignLeft)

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
   Call gErrhandler.LogError(MODULE_NAME, "MskAddress2_Change")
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
   If MskAddress.Text <> gConstOrgAddressFormat Then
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

sMsgCaption = "รหัสประเภทพัสดุจาก"

If KeyCode = vbKeyReturn Then
   If Trim$(txtTypeCodeFrom.Text) <> "" Then
      If Not Check_Part_Type(txtTypeCodeFrom.Text, sMsgCaption) Then GoTo BEFORE_EXIT
      If Not GetPart_Type_Code(txtTypeCodeFrom, txtDescMachTypeFrom, sMsgCaption) Then GoTo BEFORE_EXIT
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

sMsgCaption = "รหัสประเภทพัสดุถึง"

If KeyCode = vbKeyReturn Then
   If Trim$(txtTypeCodeTo.Text) <> "" Then
      If Not Check_Part_Type(txtTypeCodeTo.Text, sMsgCaption) Then GoTo BEFORE_EXIT
      If Not GetPart_Type_Code(txtTypeCodeTo, txtDescMachTypeTo, sMsgCaption) Then GoTo BEFORE_EXIT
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
Dim frm As frmEMSS815
Dim sOrgCode As String
Set frm = New frmEMSS815

frm.gAMPHUR_LEVEL = "Y"
frm.gService_Type = gUser.Org_Level
frm.gService_Option = gOrgIntType.Internal
frm.gWITH_IN_ORG_LOGIN = FLAG_N
frm.gINCLUDE_SUB_ORG = FLAG_Y
frm.gCase = gConstCaseE8_EMSS805
frm.gSCREEN_ID = "EMSS815"
frm.gTITLE_NAME = "ค้นหา" & lblOrg.Caption
frm.show vbModal
If Not frm.SelectCancel Then
   sOrgCode = frm.gORG_CODE
   sOrgCode = sOrgCode & "-" & frm.gORG_SUBCODE
   mskAd.Text = sOrgCode
   mskAd.tag = frm.gORG_ID
   DescAdderss.Text = frm.gOrg_Name
   mLock.UnlockUI
   If mskAd.enabled Then mskAd.SetFocus
End If

Unload frm

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOrg_Addresss")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
End Sub

Private Sub ShowPopUpPartType(typeCode As SmartTextBox, typeDesc As SmartTextBox)
On Error GoTo ErrHandle
Dim t As SmartTextBox
Set t = typeCode
Dim frm As frmEMSS814 'ค้นรหัสประเภท
Set frm = New frmEMSS814
frm.gCase = gConstCasePART_TYPE
frm.gSCREEN_ID = "EMSS814"
frm.gTITLE_NAME = "ค้นหา" & lblDescMachTypeFrom.Caption
Load frm
If frm.gLoadForm Then
   frm.show vbModal
   If frm.gConfirm Then
      typeCode.Text = frm.gPART_TYPE_CODE
      typeDesc.Text = frm.gPART_TYPE_NAME
      Call ClearGrid
   End If
End If
Unload frm
 
BEFORE_EXIT:
   If Not frm Is Nothing Then Set frm = Nothing
   Exit Sub
ErrHandle:
   If Not frm Is Nothing Then Set frm = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpPartType")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpPartType", gErrhandler.LastErrMsg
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
         If Not GetOrg_ID(MskAddress2, lblOrg.Caption & " (ถึง)", txtDescAdderss2) Then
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

''############################## รหัสประเภทพัสดุ ########################################
   If Trim$(txtTypeCodeFrom.Text) = "" And Trim$(txtTypeCodeTo.Text) = "" Then ValidateData = True: GoTo BEFORE_EXIT
      
   sMsg = lblDescMachTypeFrom.Caption & " (จาก)"
   If Not Validate_PartTypeCode(txtTypeCodeFrom, txtDescMachTypeFrom, sMsg) Then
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
   
   If Not Validate_PartTypeCode(txtTypeCodeTo, txtDescMachTypeTo, sMsg) Then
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

ValidateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function Validate_PartTypeCode(txtEQ_TypeCode As SmartTextBox, txtDesc_EQ_TypeCode As SmartTextBox, ByVal pCation As String, Optional ByVal isRequire As Boolean = True) As Boolean
On Error GoTo ErrHandle

Validate_PartTypeCode = False

If Not isRequire Then
   If Trim$(txtEQ_TypeCode.Text) = "" Then
      Validate_PartTypeCode = True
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

If Not Check_Part_Type(txtEQ_TypeCode.Text, pCation) Then
   GoTo BEFORE_EXIT
Else
   If Not GetPart_Type_Code(txtEQ_TypeCode, txtDesc_EQ_TypeCode, pCation) Then
      GoTo BEFORE_EXIT
   End If
End If

Validate_PartTypeCode = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_PartTypeCode")
   Err.Raise gErrhandler.LastErrNo, "Validate_PartTypeCode", gErrhandler.LastErrMsg
End Function
Private Function GetPart_Type_Code(txtEqType As SmartTextBox, txtDescEqType As SmartTextBox, ByVal pCation As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim sEQ_Type As String
Dim pData(1) As String
Dim mServiceName As String
GetPart_Type_Code = False

sEQ_Type = Trim$(txtEqType.Text)

pSASD = gSaSc.SASDAlloc
If Not modUtil.SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "PART_TYPE_CODE", sEQ_Type) Then GoTo BEFORE_EXIT

mServiceName = "E6_GetPartType"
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

pData(0) = SASDGetValue_Array(gSaSc, rcode, "PART_TYPE_ID", 0)
pData(1) = SASDGetValue_Array(gSaSc, rcode, "PART_TYPE_NAME", 0)
txtDescEqType.Text = pData(1)

GetPart_Type_Code = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetPart_Type_Code")
   Err.Raise gErrhandler.LastErrNo, "GetPart_Type_Code", gErrhandler.LastErrMsg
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

Private Function Check_Part_Type(ByVal pType As String, ByVal pCaption As String) As Boolean
On Error GoTo ErrHandle

Check_Part_Type = False
If Len(pType) <> 2 Then
   Call GetResMsg(0, GetMsg(Invalid_Data, pCaption, "[ตัวเลข 2 หลัก]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
End If
Check_Part_Type = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Check_Part_Type")
   Err.Raise gErrhandler.LastErrNo, "Check_Part_Type", gErrhandler.LastErrMsg
End Function
Private Function LoadData() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim lngRowcount As Long
   Dim sData As String
   Dim pData() As String
   Dim i As Long
   Dim in_SERVICE_OPTION As String
   Dim in_DOC_NO As String
   Dim in_BUDGET_YEAR As String
   Dim in_PART_TYPE_CODE_FROM As String
   Dim in_PART_TYPE_CODE_TO As String
   Dim in_FLAG_EXCEED As String
   Dim in_ORG_CODE_FROM As String
   Dim in_ORG_CODE_TO As String

Dim temp As String
   Dim out_ORG_CODE_SCODE As String
   Dim out_ORG_NAME As String
   Dim out_make_code As String
   Dim out_MAKE_NAME As String
   Dim out_PART_CODE As String
   Dim out_PART_NAME As String
   Dim out_QUANTITY As String
   Dim out_UNIT_PRICE As String
   Dim out_SUM_PRICE As String
   Dim out_DOC_DATE As String
   Dim out_JN6_DOC_DATE As String
   Dim out_OPINION_REMARK As String
   Dim out_JN5_REMARK As String
   Dim out_DOC_NO As String
   
   Dim lng_ORG_CODE_SCODE As Long
   Dim lng_ORG_ID As Long
   Dim lng_ORG_NAME As Long
   Dim lng_make_code As Long
   Dim lng_MAKE_NAME As Long
   Dim lng_PART_CODE As Long
   Dim lng_PART_NAME As Long
   Dim lng_QUANTITY As Long
   Dim lng_UNIT_PRICE As Long
   Dim lng_SUM_PRICE As Long
   Dim lng_doc_date As Long
   Dim lng_JN6_DOC_DATE As Long
   Dim lng_OPINION_REMARK As Long
   Dim lng_JN5_REMARK As Long
   Dim lng_DOC_NO As Long
   Dim blnFlagOverLimitRows As Boolean
   
   Dim mServiceName As String
   Dim blnEOF As Boolean
   Dim sSplit As Variant
   
   LoadData = False
   mCArray.Clear
   
   in_SERVICE_OPTION = "1"
   in_BUDGET_YEAR = Trim$(txtYear.Text)

If Trim$(txtTypeCodeFrom.Text) <> "" And Trim$(txtTypeCodeTo.Text) <> "" Then
 in_PART_TYPE_CODE_FROM = Trim$(txtTypeCodeFrom.Text)
 in_PART_TYPE_CODE_TO = Trim$(txtTypeCodeTo.Text)
End If

If MskAddress.Text <> gConstOrgAddressFormat Then
      in_ORG_CODE_FROM = Replace$(Trim$(MskAddress.Text), "-", "")
End If
If MskAddress2.Text <> gConstOrgAddressFormat Then
      in_ORG_CODE_TO = Replace$(Trim$(MskAddress2.Text), "-", "")
End If

pSASD = gSaSc.SASDAlloc
If Not modUtil.SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", in_SERVICE_OPTION) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", in_BUDGET_YEAR) Then GoTo BEFORE_EXIT

If Trim$(txtTypeCodeFrom.Text) <> "" And Trim$(txtTypeCodeTo.Text) <> "" Then
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "PART_TYPE_CODE_FROM", in_PART_TYPE_CODE_FROM) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "PART_TYPE_CODE_TO", in_PART_TYPE_CODE_TO) Then GoTo BEFORE_EXIT
End If

If in_ORG_CODE_FROM <> "" Then
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_CODE_FROM", in_ORG_CODE_FROM) Then GoTo BEFORE_EXIT
End If

If in_ORG_CODE_TO <> "" Then
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_CODE_TO", in_ORG_CODE_TO) Then GoTo BEFORE_EXIT
Else
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_CODE_TO", in_ORG_CODE_FROM) Then GoTo BEFORE_EXIT
End If

mServiceName = "E8_SrhQueryJN5"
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
out_make_code = SASDGetValue(gSaSc, rcode, "MAKE_CODE")
out_MAKE_NAME = SASDGetValue(gSaSc, rcode, "MAKE_NAME")
out_PART_CODE = SASDGetValue(gSaSc, rcode, "PART_CODE")
out_PART_NAME = SASDGetValue(gSaSc, rcode, "PART_NAME")
out_QUANTITY = SASDGetValue(gSaSc, rcode, "QUANTITY")
out_UNIT_PRICE = SASDGetValue(gSaSc, rcode, "UNIT_PRICE")
out_SUM_PRICE = SASDGetValue(gSaSc, rcode, "SUM_PRICE")
out_DOC_DATE = SASDGetValue(gSaSc, rcode, "DOC_DATE")
out_JN6_DOC_DATE = SASDGetValue(gSaSc, rcode, "JN6_DOC_DATE")
out_OPINION_REMARK = SASDGetValue(gSaSc, rcode, "OPINION_REMARK")
out_JN5_REMARK = SASDGetValue(gSaSc, rcode, "JN5_REMARK")
out_DOC_NO = SASDGetValue(gSaSc, rcode, "DOC_NO")


lngRowcount = SASDGetValue(gSaSc, rcode, ROW_COUNT)
ReDim pData(CONST_COL_COUNT - 1) As String
   lng_ORG_CODE_SCODE = 1
   lng_ORG_ID = 1:     lng_ORG_NAME = 1
   lng_make_code = 1:                    lng_MAKE_NAME = 1
   lng_PART_CODE = 1:                     lng_PART_NAME = 1
   lng_QUANTITY = 1:                         lng_UNIT_PRICE = 1
   lng_SUM_PRICE = 1:                        lng_JN5_REMARK = 1
   lng_DOC_NO = 1
   lng_doc_date = 1
   lng_JN6_DOC_DATE = 1
   lng_OPINION_REMARK = 1
For i = 1 To lngRowcount

     temp = Trim$(GetParam(out_ORG_CODE_SCODE, lng_ORG_CODE_SCODE, blnEOF))
     pData(CONST_ORG_NAME) = Format_OrgAddress(temp, True) & ":" & Trim$(GetParam(out_ORG_NAME, lng_ORG_NAME, blnEOF))
     
     pData(CONST_make_code) = Trim$(GetParam(out_make_code, lng_make_code, blnEOF))
     pData(CONST_MAKE_NAME) = Trim$(GetParam(out_MAKE_NAME, lng_MAKE_NAME, blnEOF))
     pData(CONST_PART_NAME) = Trim$(GetParam(out_PART_NAME, lng_PART_NAME, blnEOF))
     pData(CONST_QUANTITY) = Format(val(Trim$(GetParam(out_QUANTITY, lng_QUANTITY, blnEOF))), "#,##0")
     pData(CONST_UNIT_PRICE) = Format(val(Trim$(GetParam(out_UNIT_PRICE, lng_UNIT_PRICE, blnEOF))), "#,##0.00")
     pData(CONST_SUM_PRICE) = Format(val(Trim$(GetParam(out_SUM_PRICE, lng_SUM_PRICE, blnEOF))), "#,##0.00")
     
     pData(CONST_DOC_DATE) = Trim$(GetParam(out_DOC_DATE, lng_doc_date, blnEOF))
     pData(CONST_JN6_DOC_DATE) = Trim$(GetParam(out_JN6_DOC_DATE, lng_JN6_DOC_DATE, blnEOF))
     pData(CONST_OPINION_REMARK) = Trim$(GetParam(out_OPINION_REMARK, lng_OPINION_REMARK, blnEOF))
     
     pData(CONST_JN5_REMARK) = Trim$(GetParam(out_JN5_REMARK, lng_JN5_REMARK, blnEOF))
     pData(CONST_DOC_NO) = Trim$(GetParam(out_DOC_NO, lng_DOC_NO, blnEOF))
     
'     ThaiDate(
      If pData(CONST_DOC_DATE) <> "" Then
         pData(CONST_DOC_DATE) = ThaiDate(pData(CONST_DOC_DATE))
      End If

      If pData(CONST_JN6_DOC_DATE) <> "" Then
         pData(CONST_JN6_DOC_DATE) = ThaiDate(pData(CONST_JN6_DOC_DATE))
      End If

   mCArray.Add pData
   DoEvents
Next
mCGridEx.Rebind

If blnFlagOverLimitRows Then
   'Call GetResMsg(0, GetMsg(Over_Limit_Data_Return, "[" & lngRowCount & " Record]" & vbNewLine), , vbInformation, MSG_TITLE_INFORMATION)
   Call ShowMsgOverLimitRows(gSaSc, lngRowcount)
End If

LoadData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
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
