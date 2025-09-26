VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS108s 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาข้อมูลการถัวจ่ายเงินงบประมาณ [frmACCS108s]"
   ClientHeight    =   7200
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   11865
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7200
   ScaleWidth      =   11865
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6795
      Left            =   90
      TabIndex        =   15
      Top             =   -90
      Width           =   11715
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   2235
         Left            =   120
         TabIndex        =   16
         Top             =   120
         Width           =   11475
         Begin VB.OptionButton optNotAppr 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ไม่อนุมัติให้ถัวจ่าย"
            Height          =   315
            Left            =   5010
            TabIndex        =   28
            Top             =   1770
            Width           =   1605
         End
         Begin VB.OptionButton optSend 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ส่งส่วนกลาง"
            Height          =   315
            Left            =   2400
            TabIndex        =   27
            Top             =   1770
            Width           =   1215
         End
         Begin EMS.ComboSelect cboTransEXP 
            Height          =   315
            Index           =   1
            Left            =   6990
            TabIndex        =   26
            Top             =   1380
            Width           =   4275
            _ExtentX        =   7541
            _ExtentY        =   556
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin EMS.ComboSelect cboTransEXP 
            Height          =   315
            Index           =   0
            Left            =   1635
            TabIndex        =   25
            Top             =   1380
            Width           =   4275
            _ExtentX        =   7541
            _ExtentY        =   556
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin VB.ComboBox cboBudgetYear 
            Height          =   315
            Left            =   1635
            Style           =   2  'Dropdown List
            TabIndex        =   23
            Top             =   240
            Width           =   1515
         End
         Begin VB.OptionButton optAll 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ทั้งหมด"
            Height          =   315
            Left            =   6705
            TabIndex        =   9
            Top             =   1770
            Value           =   -1  'True
            Width           =   885
         End
         Begin VB.OptionButton optAppr 
            BackColor       =   &H00FFFFFF&
            Caption         =   "อนุมัติถัวจ่าย"
            Height          =   315
            Left            =   3690
            TabIndex        =   8
            Top             =   1770
            Width           =   1245
         End
         Begin VB.OptionButton optCreate 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ร่าง"
            Height          =   315
            Left            =   1650
            TabIndex        =   7
            Top             =   1770
            Width           =   675
         End
         Begin VB.CommandButton cmdClearCond 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   9960
            TabIndex        =   11
            Top             =   700
            Width           =   1335
         End
         Begin VB.CommandButton cmdCalen 
            Height          =   315
            Index           =   0
            Left            =   2820
            Style           =   1  'Graphical
            TabIndex        =   4
            TabStop         =   0   'False
            Top             =   990
            Width           =   375
         End
         Begin VB.CommandButton cmdCalen 
            Height          =   315
            Index           =   1
            Left            =   5145
            Style           =   1  'Graphical
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   990
            Width           =   375
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   9960
            TabIndex        =   10
            Top             =   255
            Width           =   1335
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Left            =   2400
            TabIndex        =   1
            TabStop         =   0   'False
            Top             =   615
            Width           =   375
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   0
            Left            =   1635
            TabIndex        =   3
            Top             =   990
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   1
            Left            =   3945
            TabIndex        =   5
            Top             =   990
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Left            =   2820
            TabIndex        =   2
            TabStop         =   0   'False
            Top             =   615
            Width           =   4260
            _ExtentX        =   7514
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
         Begin MSMask.MaskEdBox mskOrgCode 
            Height          =   315
            Left            =   1635
            TabIndex        =   0
            Top             =   615
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin VB.Label lblBudgetYear 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   645
            TabIndex        =   24
            Top             =   300
            Width           =   870
         End
         Begin VB.Label lblSolutions 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ขั้นตอน"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   750
            TabIndex        =   22
            Top             =   1800
            Width           =   795
         End
         Begin VB.Label lblTransferEXP 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "เป็นรายการ"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   1
            Left            =   6075
            TabIndex        =   21
            Top             =   1440
            Width           =   840
         End
         Begin VB.Label lblTransferDate 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ถัวจ่าย"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   0
            Left            =   525
            TabIndex        =   20
            Top             =   1050
            Width           =   1020
         End
         Begin VB.Label lblTransferDate 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   1
            Left            =   3165
            TabIndex        =   19
            Top             =   1050
            Width           =   690
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "หน่วยงาน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   825
            TabIndex        =   18
            Top             =   675
            Width           =   720
         End
         Begin VB.Label lblTransferEXP 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "จากรายการ"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   0
            Left            =   735
            TabIndex        =   17
            Top             =   1440
            Width           =   810
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   4275
         Left            =   120
         TabIndex        =   14
         Top             =   2400
         Width           =   11475
         _ExtentX        =   20241
         _ExtentY        =   7541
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
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmACCS108s.frx":0000
         FormatStyle(2)  =   "frmACCS108s.frx":015C
         FormatStyle(3)  =   "frmACCS108s.frx":020C
         FormatStyle(4)  =   "frmACCS108s.frx":02C0
         FormatStyle(5)  =   "frmACCS108s.frx":0398
         FormatStyle(6)  =   "frmACCS108s.frx":0450
         FormatStyle(7)  =   "frmACCS108s.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS108s.frx":0550
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   10470
      TabIndex        =   13
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   90
      TabIndex        =   12
      Top             =   6720
      Width           =   1335
   End
End
Attribute VB_Name = "frmACCS108s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS108s"
Private Const SCREEN_ID = "ACCS108s"
Private Const TITLE_NAME = "ค้นหาข้อมูลการถัวจ่ายเงินงบประมาณ"

Private Enum COL
   C_TRANSFER_ID = 0
   C_TRANSFER_DATE
   C_FR_EXP_NAME
   C_TO_EXP_NAME
   C_TRANSFER_AMT
   C_STAGE
   C_COUNT
End Enum

Private mTransferID As String

Private mCGridEX As CGridEX
Private mCArray As CgrdArray

Dim clsExp As clsPipeData
Dim mCExp As clsExpense
Dim mCOrg As clsOrg

Private mLockOrg As Boolean

Dim blnEOF As Boolean
Dim mSelected As Boolean

Public Property Get P_TRANSFER_ID() As String
   P_TRANSFER_ID = mTransferID
End Property

Public Property Let P_LOCK_ORG(Flag As Boolean)
   mLockOrg = Flag
End Property

Public Property Get P_SELECTED() As Boolean
   P_SELECTED = mSelected
End Property

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, True, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ID", 1, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ถัวจ่าย", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จากรายการ", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เป็นรายการ", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นตอน", 3, jgexAlignLeft)
   
   m_TotalWidth = 19
   
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, GRID_ROW_HEADER_WIDTH)
   Call mCArray.init(COL.C_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)
      
   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim WhichErr As Enum_ErrorType

   ValidateData = False
   
   If cboBudgetYear.listindex = -1 Then
      Call GetResMsg(0, GetMsg(Require_Data_Combo, lblBudgetYear.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboBudgetYear.Visible And cboBudgetYear.Enabled Then
         cboBudgetYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If Trim$(mskOrgCode.text) = gConstOrgFormat Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblOrg.Caption, "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If mskOrgCode.Visible And mskOrgCode.Enabled Then mskOrgCode.SetFocus
      GoTo BEFORE_EXIT
   Else
      If Not GetOrg_Acc(mCOrg, mskOrgCode, ALL_ORG) Then GoTo BEFORE_EXIT
      txtOrgName.text = mCOrg.Org_Name
   End If
   
   If Not AccValidate_Date_FromTo_Ex(mskDate(IDX.I_FR), mskDate(IDX.I_TO), _
                                     lblTransferDate(IDX.I_FR).Caption, _
                                     lblTransferDate(IDX.I_TO).Caption, _
                                     False, False, , WhichErr) Then
      Select Case WhichErr
         Case ERR_TYPE_FROM
            mLock.UnlockUI
            If mskDate(IDX.I_FR).Visible And mskDate(IDX.I_FR).Enabled Then mskDate(IDX.I_FR).SetFocus
            GoTo BEFORE_EXIT
         Case ERR_TYPE_TO
            mLock.UnlockUI
            If mskDate(IDX.I_TO).Visible And mskDate(IDX.I_TO).Enabled Then mskDate(IDX.I_TO).SetFocus
            GoTo BEFORE_EXIT
      End Select
   End If
   
   ValidateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim lngSin As Long
Dim lngSout As Long
Dim RowCount As Long
Dim pData() As String
Dim cls As clsPipeData

Dim i As Long

Dim sDateFrom As String
Dim sDateTo As String

Dim sFromExpID As String
Dim sToExpID As String

Dim sStage As String

Dim iCboExpFromListIndex As Integer
Dim iCboExpTolistIndex As Integer

Dim sServiceName As String

   LoadData = False
   
   mCArray.Clear
   mCGridEX.Rebind
      
   sServiceName = "A1_LstTransferMoney"
   
   iCboExpFromListIndex = cboTransEXP(IDX.I_FR).listindex
   iCboExpTolistIndex = cboTransEXP(IDX.I_TO).listindex
   
   'Assign Data
   sDateFrom = DateDMY2YMD(Trim$(mskDate(IDX.I_FR).text))
   sDateTo = DateDMY2YMD(Trim$(mskDate(IDX.I_TO).text))
      
   If cboTransEXP(IDX.I_FR).listindex = 0 Then
      sFromExpID = ""
   Else
      sFromExpID = mCExp.EXP_ID(iCboExpFromListIndex, IDX.I_FR)
   End If
   
   If cboTransEXP(IDX.I_TO).listindex = 0 Then
      sToExpID = ""
   Else
      sToExpID = mCExp.EXP_ID(iCboExpTolistIndex, IDX.I_TO)
   End If
   
   sStage = "" 'Default Null ค้นหทั้งหมด -> NULL
   If optCreate.value Then
      sStage = CONST_STAGE_DRAFT_DOCUMENT
   ElseIf optAppr.value Then
      sStage = CONST_STAGE_APPROVE_DOCUMENT
   ElseIf optSend.value Then
      sStage = CONST_STAGE_SENT_TO_CENTER
   ElseIf optNotAppr.value Then
      sStage = CONST_STAGE_NOT_APPR_DOC
   End If
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_YEAR", cboBudgetYear.text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", mCOrg.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "TRANSFER_DATE_FROM", sDateFrom) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "TRANSFER_DATE_TO", sDateTo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "FROM_EXP_ID", sFromExpID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "TO_EXP_ID", sToExpID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "STAGE", sStage) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   RowCount = val(SASDGetValue(gSaSc, lngSout, row_count))
   
   Set cls = New clsPipeData
   Call cls.init(gSaSc, columnpipe, RowCount, COL.C_COUNT, lngSout)
   
   Call cls.SetValue(COL.C_TRANSFER_ID, "TRANSFER_ID")
   Call cls.SetValue(COL.C_TRANSFER_DATE, "TRANSFER_DATE")
   Call cls.SetValue(COL.C_FR_EXP_NAME, "FR_EXP_NAME")
   Call cls.SetValue(COL.C_TO_EXP_NAME, "TO_EXP_NAME")
   Call cls.SetValue(COL.C_TRANSFER_AMT, "TRANSFER_AMT")
   Call cls.SetValue(COL.C_STAGE, "STAGE")
   
   ReDim pData(COL.C_COUNT) As String
   
   For i = 0 To RowCount - 1
   
      pData(COL.C_TRANSFER_ID) = cls.GetValue(COL.C_TRANSFER_ID)
      pData(COL.C_TRANSFER_DATE) = ThaiDate(cls.GetValue(COL.C_TRANSFER_DATE))
      pData(COL.C_FR_EXP_NAME) = cls.GetValue(COL.C_FR_EXP_NAME)
      pData(COL.C_TO_EXP_NAME) = cls.GetValue(COL.C_TO_EXP_NAME)
      pData(COL.C_TRANSFER_AMT) = Format_Number(cls.GetValue(COL.C_TRANSFER_AMT), , True)
      pData(COL.C_STAGE) = cls.GetValue(COL.C_STAGE)
      
      If pData(COL.C_STAGE) = CONST_STAGE_DRAFT_DOCUMENT Then
         pData(COL.C_STAGE) = CONST_TEXT_DOC_STAGE_D
      ElseIf pData(COL.C_STAGE) = CONST_STAGE_APPROVE_DOCUMENT Then
         pData(COL.C_STAGE) = CONST_TEXT_DOC_STAGE_A & "ถัวจ่าย"
      ElseIf pData(COL.C_STAGE) = CONST_STAGE_SENT_TO_CENTER Then
         pData(COL.C_STAGE) = CONST_TEXT_DOC_STAGE_S
      ElseIf pData(COL.C_STAGE) = CONST_STAGE_NOT_APPR_DOC Then
         pData(COL.C_STAGE) = CONST_TEXT_DOC_STAGE_C & "ให้ถัวจ่าย"
      End If

      mCArray.Add pData
   Next i

   mCGridEX.Rebind
   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub ClearField()
On Error GoTo ErrHandle

   mskOrgCode.text = gConstOrgAddressFormat
   mskDate(IDX.I_FR).text = gConstMskDate
   mskDate(IDX.I_TO).text = gConstMskDate
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub cboBudgetYear_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call mCExp.init(mCOrg.ORG_ID, cboBudgetYear.text, Exp_All, CStr(IIf(gUser.ORG_CENTER = FLAG_N, FLAG_Y, "")))
   Call mCExp.LoadData_CboExpenseName(cboTransEXP(IDX.I_FR), True)
   Call mCExp.LoadData_CboExpenseName(cboTransEXP(IDX.I_TO), True)
   
   mCArray.Clear
   mCGridEX.Rebind
   
   cmdChoose.Enabled = False

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboBudgetYear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle

   mCArray.Clear
   mCGridEX.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub cboTransEXP_Change(Index As Integer)
On Error GoTo ErrHandle

   Call ClearGrid
   cmdChoose.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboTransEXP_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClearCond_Click()
On Error GoTo ErrHandle
Dim ctl As control

'   If gUser.ORG_CENTER = "Y" Then
'      mskOrgCode.text = gConstOrgAddressFormat
'      txtOrgName.text = ""
'   End If
   
   mskOrgCode.text = Format_OrgAddress(gUser.ORG_FULLCODE)
   txtOrgName.text = gUser.Org_Name
   
   mskDate(IDX.I_FR) = gConstMskDate
   mskDate(IDX.I_TO) = gConstMskDate
   
   cboTransEXP(IDX.I_FR).listindex = 0
   cboTransEXP(IDX.I_TO).listindex = 0
   optAll.value = True
   
   Call ClearGrid
   cmdChoose.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClearCond_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub InitCtrlProperty()
On Error GoTo ErrHandle
Dim i As Integer

   Call SetCtrlProperty(cboBudgetYear, i)
   Call SetCtrlProperty(mskOrgCode, i)
   Call SetCtrlProperty(cmdFind, i)
   Call SetSmartTextBoxProperty(txtOrgName, i, True)
   
   Call SetCtrlProperty(mskDate(IDX.I_FR), i)
   Call SetCtrlProperty(cmdCalen(IDX.I_FR), i)
   
   Call SetCtrlProperty(mskDate(IDX.I_TO), i)
   Call SetCtrlProperty(cmdCalen(IDX.I_TO), i)
   
   Call SetCtrlProperty(cboTransEXP(IDX.I_FR), i)
   Call SetCtrlProperty(cboTransEXP(IDX.I_TO), i)
   
   Call SetCtrlProperty(optCreate, i)
   Call SetCtrlProperty(optSend, i)
   Call SetCtrlProperty(optAppr, i)
   Call SetCtrlProperty(optNotAppr, i)
   Call SetCtrlProperty(optAll, i)
   
   Call SetCtrlProperty(cmdSearch, i)
   Call SetCtrlProperty(cmdClearCond, i)
   
   Call SetCtrlProperty(grdData, i)
   
   Call SetCtrlProperty(cmdChoose, i)
   Call SetCtrlProperty(cmdExit, i)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCtrlProperty")
   Err.Raise gErrhandler.LastErrNo, "InitCtrlProperty", gErrhandler.LastErrMsg
End Sub

' ###################### EVENT ZONE ######################

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   Call DoExit
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFind_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not OnCmdOrgClick(mskOrgCode, txtOrgName, mCOrg) Then GoTo BEFORE_EXIT
   
   If mCOrg.ORG_CENTER = FLAG_Y Then
      Call LoadDataCBO_BudgetYear(cboBudgetYear, B_CENTER_BUDGET, mCOrg.ORG_ID)
   Else
      Call LoadDataCBO_BudgetYear(cboBudgetYear, B_BRANCH_BUDGET, mCOrg.ORG_ID)
   End If
   
   cmdChoose.Enabled = False
   Call ClearGrid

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

Private Sub cmdChoose_Click()
On Error GoTo ErrHandle
  
   mTransferID = Trim$(mCArray.data(grdData.RowIndex(grdData.row), COL.C_TRANSFER_ID))
   mSelected = True

   Call DoExit
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdChoose_Click")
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
   
   cmdChoose.Enabled = False
   
   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not LoadData Then GoTo BEFORE_EXIT
   
   cmdChoose.Enabled = True

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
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
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   Set mCOrg = New clsOrg
   Set mCExp = New clsExpense
   
   Me.tag = SCREEN_ID
   Me.Caption = SetFormCaption(TITLE_NAME, SCREEN_ID)

   Call InitForm_Style(Me, True, True)
   Call initGrid
   Call InitCtrlProperty
   cmdChoose.Enabled = False
   
   mskOrgCode.text = Format_OrgAddress(gUser.ORG_FULLCODE)
   txtOrgName.text = gUser.Org_Name
   
   Call LoadP2PicCalen(cmdCalen(IDX.I_FR), cmdCalen(IDX.I_TO))
   
   mCOrg.ORG_ID = gUser.ORG_ID
   mCOrg.ORG_CENTER = gUser.ORG_CENTER
   
   If gUser.ORG_CENTER = "Y" Then
      mskOrgCode.Enabled = True
      cmdFind.Enabled = True
      
      If Not LoadDataCBO_BudgetYear(cboBudgetYear, B_CENTER_BUDGET, mCOrg.ORG_ID) Then GoTo BEFORE_EXIT
   Else
      mskOrgCode.Enabled = False
      cmdFind.Enabled = False
      
      If Not LoadDataCBO_BudgetYear(cboBudgetYear, B_BRANCH_BUDGET, mCOrg.ORG_ID) Then GoTo BEFORE_EXIT
   End If
   
   If Not GetOrg_Acc(mCOrg, mskOrgCode, ALL_ORG) Then GoTo BEFORE_EXIT
   If Not mCExp.init(mCOrg.ORG_ID, cboBudgetYear.text, Exp_All, CStr(IIf(gUser.ORG_CENTER = FLAG_N, FLAG_Y, ""))) Then GoTo BEFORE_EXIT
   If Not mCExp.LoadData_CboExpenseName(cboTransEXP(0), True) Then GoTo BEFORE_EXIT
   If Not mCExp.LoadData_CboExpenseName(cboTransEXP(1), True) Then GoTo BEFORE_EXIT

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

Private Sub cmdCalen_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClickCalendar(mskDate(Index))
   If Not mLock Is Nothing Then mLock.UnlockUI
   If mskDate(Index).Enabled Then mskDate(Index).SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCalen_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set mCExp = Nothing
   Set frmACCS108s = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub grdData_DblClick()
On Error GoTo ErrHandle

   If grdData.ItemCount <= 0 Then GoTo BEFORE_EXIT

   mTransferID = Trim$(mCArray.data(grdData.RowIndex(grdData.row), COL.C_TRANSFER_ID))
   mSelected = True
   
   Call DoExit
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set mCOrg = New clsOrg
   txtOrgName.text = ""

   Call ClearGrid
   cmdChoose.Enabled = False

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskOrgCode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   If Not GetOrg_Acc(mCOrg, mskOrgCode, ALL_ORG) Then
      mskOrgCode.text = gConstOrgAddressFormat
      GoTo BEFORE_EXIT
   Else
      If mCOrg.ORG_CENTER = FLAG_Y Then
         Call LoadDataCBO_BudgetYear(cboBudgetYear, B_CENTER_BUDGET, mCOrg.ORG_ID)
      Else
         Call LoadDataCBO_BudgetYear(cboBudgetYear, B_BRANCH_BUDGET, mCOrg.ORG_ID)
      End If
   End If
   
   txtOrgName.text = mCOrg.Org_Name
   
BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle

   Call ClearGrid
   cmdChoose.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_GotFocus(Index As Integer)
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDate(Index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optAll_Click()
On Error GoTo ErrHandle

   Call ClearGrid
   cmdChoose.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optAll_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optAppr_Click()
On Error GoTo ErrHandle

   Call ClearGrid
   cmdChoose.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optAppr_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optCreate_Click()
On Error GoTo ErrHandle

   Call ClearGrid
   cmdChoose.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optCreate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optNotAppr_Click()
On Error GoTo ErrHandle

   Call ClearGrid
   cmdChoose.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optNotAppr_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optSend_Click()
On Error GoTo ErrHandle

   Call ClearGrid
   cmdChoose.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optSend_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
