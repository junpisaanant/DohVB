VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS865 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   9405
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   14565
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   9405
   ScaleWidth      =   14565
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6570
      Left            =   60
      TabIndex        =   11
      Top             =   -90
      Width           =   11550
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการสืบค้น"
         Height          =   1140
         Left            =   120
         TabIndex        =   12
         Top             =   135
         Width           =   11280
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Index           =   2
            Left            =   2535
            TabIndex        =   2
            TabStop         =   0   'False
            Top             =   700
            Width           =   375
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   9930
            TabIndex        =   8
            Top             =   660
            Width           =   1185
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   9930
            TabIndex        =   7
            Top             =   225
            Width           =   1185
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Index           =   0
            Left            =   6660
            TabIndex        =   5
            TabStop         =   0   'False
            Top             =   700
            Width           =   375
         End
         Begin EMS.SmartTextBox txtDescAdderss 
            Height          =   315
            Left            =   2940
            TabIndex        =   3
            TabStop         =   0   'False
            Top             =   700
            Width           =   2640
            _ExtentX        =   4657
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
            Left            =   1815
            TabIndex        =   0
            Top             =   330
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
         Begin MSMask.MaskEdBox MskAddress 
            Height          =   315
            Left            =   1815
            TabIndex        =   1
            Top             =   700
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
            Left            =   7060
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   700
            Width           =   2640
            _ExtentX        =   4657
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
            Left            =   5925
            TabIndex        =   4
            Top             =   700
            Width           =   690
            _ExtentX        =   1217
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ศูนย์เครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   500
            TabIndex        =   15
            Top             =   765
            Width           =   1260
         End
         Begin VB.Label lblYear 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ประจำปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   455
            TabIndex        =   14
            Top             =   375
            Width           =   1305
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5660
            TabIndex        =   13
            Top             =   765
            Width           =   225
         End
      End
      Begin GridEX20.GridEX GridEX1 
         Height          =   5170
         Left            =   120
         TabIndex        =   16
         Top             =   1320
         Width           =   11280
         _ExtentX        =   19897
         _ExtentY        =   9128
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
         FormatStyle(1)  =   "frmEMSS865.frx":0000
         FormatStyle(2)  =   "frmEMSS865.frx":015C
         FormatStyle(3)  =   "frmEMSS865.frx":020C
         FormatStyle(4)  =   "frmEMSS865.frx":02C0
         FormatStyle(5)  =   "frmEMSS865.frx":0398
         FormatStyle(6)  =   "frmEMSS865.frx":0450
         ImageCount      =   0
         PrinterProperties=   "frmEMSS865.frx":0530
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10245
      TabIndex        =   10
      Top             =   6525
      Width           =   1335
   End
   Begin EMS.uEMSPrintSearch ctlPrintFile 
      Height          =   495
      Left            =   60
      TabIndex        =   9
      Top             =   6495
      Width           =   9765
      _ExtentX        =   17224
      _ExtentY        =   873
   End
End
Attribute VB_Name = "frmEMSS865"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS865"
Private Const SCREEN_ID = "EMSS865"
Private Const TITLE_NAME = "สืบค้นสถานะการจำหน่ายวัสดุเครื่องจักรกล"
Private Const mDebugMode = True
Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Private Const CONST_COL_COUNT = 15
Private Const CONST_NO = 0
Private Const CONST_ORG_FULLCODE = 1
Private Const CONST_MAKE_NAME = 2
Private Const CONST_PART_NAME = 3
Private Const CONST_QUANTITY = 4
Private Const CONST_JN5_DOC_NO = 5
Private Const CONST_JN5_DOC_DATE = 6
Private Const CONST_JN6_DOC_DATE = 7
Private Const CONST_APPROVE_DATE = 8
Private Const CONST_ANN_DATE = 9
Private Const CONST_DISPOSAL_DATE = 10
Private Const CONST_P126_DOC_DATE = 11
Private Const CONST_ORG_NAME = 12
Private Const CONST_make_code = 13
Private Const CONST_PART_CODE = 14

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
If Not GetDefineAge Then GoTo BEFORE_EXIT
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
      If Len(Trim$(txtDescAddress2.Text)) > 0 Then
         pCondition = pCondition & Label1.Caption & ":" & MskAddress2.Text & " " & txtDescAddress2.Text
      End If
   End If
   ctlPrintFile.ReportCondition = pCondition
   ctlPrintFile.UseDefault = True
   ctlPrintFile.HeaderFormat = "^2|^6|^4|^5|^3|^4|^4|^4|^4|^5|^5|^4;"
   ctlPrintFile.DataFormat = "^2|<6|<4|<5|>3|^4|^4|^4|^4|^5|^5|^4;"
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
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกล", 5, jgexAlignLeft) 'ORG_FULLCODE
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อยี่ห้อ", 3, jgexAlignLeft) 'MAKE_NAME
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อพัสดุ", 4, jgexAlignLeft) 'PART_NAME
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน", 2, jgexAlignRight) 'QUANTITY
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ จน.5", 3, jgexAlignCenter) 'JN5_DOC_NO
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ จน.5", 3, jgexAlignCenter) 'JN5_DOC_DATE
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ จน.6", 3, jgexAlignCenter) 'JN6_DOC_DATE
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่อนุมัติ", 3, jgexAlignCenter) 'APPROVE_DATE
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ทำประกาศขายทอดตลาด", 4, jgexAlignCenter) 'ANN_DATE
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่บันทึกผลการขายทอดตลาด", 4, jgexAlignCenter) 'DISPOSAL_DATE
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ พ.1-26", 3, jgexAlignCenter) 'P126_DOC_DATE
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "Org_Name", 0, jgexAlignCenter, , , False) 'Org_Name
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "make_code", 0, jgexAlignCenter, , , False) 'make_code
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PART_CODE", 0, jgexAlignCenter, , , False) 'PART_CODE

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
      If MskAddress2.enabled Then MskAddress2.SetFocus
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

Validate_EQ_TypeCode = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_EQ_TypeCode")
   Err.Raise gErrhandler.LastErrNo, "Validate_EQ_TypeCode", gErrhandler.LastErrMsg
End Function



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

Private Sub txtTypeCodeFrom_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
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
   Dim lngRowcount As Long
   Dim sData As String
   Dim pData() As String
   Dim sMaskDate As String
   Dim i As Long
   Dim in_BUDGET_TYPE As String
   Dim in_BUDGET_YEAR As String
   Dim in_ORG_CODE_FROM As String
   Dim in_ORG_CODE_TO As String
   
   Dim out_ROW_COUNT As String
   Dim out_ORG_FULLCODE As String
   Dim out_ORG_NAME As String
   Dim out_make_code As String
   Dim out_MAKE_NAME As String
   Dim out_PART_CODE As String
   Dim out_PART_NAME As String
   Dim out_QUANTITY As String
   Dim out_JN5_DOC_NO As String
   Dim out_JN5_DOC_DATE As String
   Dim out_JN6_DOC_DATE As String
   Dim out_APPROVE_DATE As String
   Dim out_ANN_DATE As String
   Dim out_DISPOSAL_DATE As String
   Dim out_P126_DOC_DATE As String
   
   Dim lng_ORG_FULLCODE As Long
   Dim lng_ORG_NAME As Long
   Dim lng_make_code As Long
   Dim lng_MAKE_NAME As Long
   Dim lng_PART_CODE As Long
   Dim lng_PART_NAME As Long
   Dim lng_QUANTITY As Long
   Dim lng_JN5_DOC_NO As Long
   Dim lng_JN5_DOC_DATE As Long
   Dim lng_JN6_DOC_DATE As Long
   Dim lng_APPROVE_DATE As Long
   Dim lng_ANN_DATE As Long
   Dim lng_DISPOSAL_DATE As Long
   Dim lng_P126_DOC_DATE As Long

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

pSASD = gSaSc.SASDAlloc
If Not modUtil.SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", in_BUDGET_YEAR) Then GoTo BEFORE_EXIT

If in_ORG_CODE_FROM <> "" Then
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_CODE_FROM", in_ORG_CODE_FROM) Then GoTo BEFORE_EXIT
End If

If in_ORG_CODE_TO <> "" Then
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_CODE_TO", in_ORG_CODE_TO) Then GoTo BEFORE_EXIT
Else
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_CODE_TO", in_ORG_CODE_FROM) Then GoTo BEFORE_EXIT
End If
   
mServiceName = "E8_SrhPartStatusDisposal"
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
    out_make_code = SASDGetValue(gSaSc, rcode, "MAKE_CODE")
    out_MAKE_NAME = SASDGetValue(gSaSc, rcode, "MAKE_NAME")
    out_PART_CODE = SASDGetValue(gSaSc, rcode, "PART_CODE")
    out_PART_NAME = SASDGetValue(gSaSc, rcode, "PART_NAME")
    out_QUANTITY = SASDGetValue(gSaSc, rcode, "QUANTITY")
    out_JN5_DOC_NO = SASDGetValue(gSaSc, rcode, "JN5_DOC_NO")
    out_JN5_DOC_DATE = SASDGetValue(gSaSc, rcode, "JN5_DOC_DATE")
    out_JN6_DOC_DATE = SASDGetValue(gSaSc, rcode, "JN6_DOC_DATE")
    out_APPROVE_DATE = SASDGetValue(gSaSc, rcode, "APPROVE_DATE")
    out_ANN_DATE = SASDGetValue(gSaSc, rcode, "ANN_DATE")
    out_DISPOSAL_DATE = SASDGetValue(gSaSc, rcode, "DISPOSAL_DATE")
    out_P126_DOC_DATE = SASDGetValue(gSaSc, rcode, "P126_DOC_DATE")

lngRowcount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))
ReDim pData(CONST_COL_COUNT - 1) As String
    lng_ORG_FULLCODE = 1

    lng_ORG_NAME = 1
    lng_make_code = 1
    lng_MAKE_NAME = 1
    lng_PART_CODE = 1
    lng_PART_NAME = 1
    lng_QUANTITY = 1
    lng_JN5_DOC_NO = 1
    lng_JN5_DOC_DATE = 1
    lng_JN6_DOC_DATE = 1
    lng_APPROVE_DATE = 1
    lng_ANN_DATE = 1
    lng_DISPOSAL_DATE = 1
    lng_P126_DOC_DATE = 1
    
   For i = 1 To lngRowcount
      pData(CONST_NO) = i & ""
      pData(CONST_ORG_NAME) = Trim$(GetParam(out_ORG_NAME, lng_ORG_NAME, blnEOF))
      pData(CONST_ORG_FULLCODE) = Format_OrgAddress(Trim$(GetParam(out_ORG_FULLCODE, lng_ORG_FULLCODE, blnEOF)), True)
      pData(CONST_ORG_FULLCODE) = pData(CONST_ORG_FULLCODE) & ":" & pData(CONST_ORG_NAME)
      pData(CONST_make_code) = Trim$(GetParam(out_make_code, lng_make_code, blnEOF))
      pData(CONST_MAKE_NAME) = Trim$(GetParam(out_MAKE_NAME, lng_MAKE_NAME, blnEOF))
      pData(CONST_PART_CODE) = Trim$(GetParam(out_PART_CODE, lng_PART_CODE, blnEOF))
      pData(CONST_PART_NAME) = Trim$(GetParam(out_PART_NAME, lng_PART_NAME, blnEOF))
      pData(CONST_QUANTITY) = Trim$(GetParam(out_QUANTITY, lng_QUANTITY, blnEOF))
      pData(CONST_QUANTITY) = Format_Number(Trim$(pData(CONST_QUANTITY)), 0, True)
      pData(CONST_JN5_DOC_NO) = Trim$(GetParam(out_JN5_DOC_NO, lng_JN5_DOC_NO, blnEOF))
      
      pData(CONST_JN5_DOC_DATE) = Trim$(GetParam(out_JN5_DOC_DATE, lng_JN5_DOC_DATE, blnEOF))
      If pData(CONST_JN5_DOC_DATE) <> "" Then
         pData(CONST_JN5_DOC_DATE) = ThaiDate(pData(CONST_JN5_DOC_DATE), True)
      End If
      
      pData(CONST_JN6_DOC_DATE) = Trim$(GetParam(out_JN6_DOC_DATE, lng_JN6_DOC_DATE, blnEOF))
      If pData(CONST_JN6_DOC_DATE) <> "" Then
         pData(CONST_JN6_DOC_DATE) = ThaiDate(pData(CONST_JN6_DOC_DATE), True)
      End If
      
      pData(CONST_APPROVE_DATE) = Trim$(GetParam(out_APPROVE_DATE, lng_APPROVE_DATE, blnEOF))
      If pData(CONST_APPROVE_DATE) <> "" Then
         pData(CONST_APPROVE_DATE) = ThaiDate(pData(CONST_APPROVE_DATE), True)
      End If
      
      pData(CONST_ANN_DATE) = Trim$(GetParam(out_ANN_DATE, lng_ANN_DATE, blnEOF))
      If pData(CONST_ANN_DATE) <> "" Then
         pData(CONST_ANN_DATE) = ThaiDate(pData(CONST_ANN_DATE), True)
      End If
      
      pData(CONST_DISPOSAL_DATE) = Trim$(GetParam(out_DISPOSAL_DATE, lng_DISPOSAL_DATE, blnEOF))
      If pData(CONST_DISPOSAL_DATE) <> "" Then
         pData(CONST_DISPOSAL_DATE) = ThaiDate(pData(CONST_DISPOSAL_DATE), True)
      End If
      
      pData(CONST_P126_DOC_DATE) = Trim$(GetParam(out_P126_DOC_DATE, lng_P126_DOC_DATE, blnEOF))
      If pData(CONST_P126_DOC_DATE) <> "" Then
         pData(CONST_P126_DOC_DATE) = ThaiDate(pData(CONST_P126_DOC_DATE), True)
      End If
      mCArray.Add pData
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




