VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS110s 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ข้อมูลการโอนเงินงบประมาณคืนส่วนกลางระหว่างปี [frmACCS110s]"
   ClientHeight    =   6270
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   8790
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6270
   ScaleWidth      =   8790
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   5835
      Left            =   60
      TabIndex        =   2
      Top             =   -30
      Width           =   8685
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   1845
         Left            =   90
         TabIndex        =   4
         Top             =   120
         Width           =   8475
         Begin VB.OptionButton optDraft 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ร่าง"
            Height          =   315
            Left            =   1695
            TabIndex        =   21
            Top             =   1400
            Width           =   645
         End
         Begin VB.OptionButton optCenterSent 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ส่งให้ส่วนกลาง"
            Height          =   315
            Left            =   2430
            TabIndex        =   20
            Top             =   1400
            Width           =   1395
         End
         Begin VB.OptionButton optAll 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ทั้งหมด"
            Height          =   315
            Left            =   3900
            TabIndex        =   19
            Top             =   1400
            Value           =   -1  'True
            Width           =   885
         End
         Begin VB.ComboBox cboBudgetYear 
            Height          =   315
            ItemData        =   "frmACCS110s.frx":0000
            Left            =   1695
            List            =   "frmACCS110s.frx":0002
            Style           =   2  'Dropdown List
            TabIndex        =   17
            Top             =   680
            Width           =   1215
         End
         Begin VB.CommandButton cmdClearCond 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   365
            Left            =   7110
            TabIndex        =   9
            Top             =   720
            Width           =   1200
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   365
            Left            =   7110
            TabIndex        =   8
            Top             =   315
            Width           =   1200
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Left            =   2440
            TabIndex        =   7
            TabStop         =   0   'False
            Top             =   315
            Width           =   375
         End
         Begin VB.CommandButton cmdCalen 
            Height          =   315
            Index           =   1
            Left            =   5070
            Style           =   1  'Graphical
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   1040
            Width           =   375
         End
         Begin VB.CommandButton cmdCalen 
            Height          =   315
            Index           =   0
            Left            =   2880
            Style           =   1  'Graphical
            TabIndex        =   5
            TabStop         =   0   'False
            Top             =   1040
            Width           =   375
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   0
            Left            =   1695
            TabIndex        =   10
            Top             =   1040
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
            Left            =   3870
            TabIndex        =   11
            Top             =   1035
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
            Left            =   2850
            TabIndex        =   12
            Top             =   315
            Width           =   3780
            _ExtentX        =   6668
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
            Left            =   1695
            TabIndex        =   13
            Top             =   315
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin VB.Label lblStage 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ขั้นตอน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1110
            TabIndex        =   22
            Top             =   1460
            Width           =   525
         End
         Begin VB.Label lblBudgetYear 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   765
            TabIndex        =   18
            Top             =   740
            Width           =   870
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หน่วยงาน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   945
            TabIndex        =   16
            Top             =   375
            Width           =   690
         End
         Begin VB.Label lblDateReturnTo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3615
            TabIndex        =   15
            Top             =   1095
            Width           =   180
         End
         Begin VB.Label lblDateReturnFrom 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่บันทึกโอนเงิน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   330
            TabIndex        =   14
            Top             =   1100
            Width           =   1305
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   3732
         Left            =   90
         TabIndex        =   3
         Top             =   2000
         Width           =   8475
         _ExtentX        =   14949
         _ExtentY        =   6588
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
         FormatStyle(1)  =   "frmACCS110s.frx":0004
         FormatStyle(2)  =   "frmACCS110s.frx":0160
         FormatStyle(3)  =   "frmACCS110s.frx":0210
         FormatStyle(4)  =   "frmACCS110s.frx":02C4
         FormatStyle(5)  =   "frmACCS110s.frx":039C
         FormatStyle(6)  =   "frmACCS110s.frx":0454
         FormatStyle(7)  =   "frmACCS110s.frx":0534
         ImageCount      =   0
         PrinterProperties=   "frmACCS110s.frx":0554
      End
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   60
      TabIndex        =   1
      Top             =   5835
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   7410
      TabIndex        =   0
      Top             =   5835
      Width           =   1335
   End
End
Attribute VB_Name = "frmACCS110s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS110s"
Private Const SCREEN_ID = "ACCS110s"
Private Const TITLE_NAME = "ข้อมูลการโอนเงินงบประมาณกลับส่วนกลางระหว่างปี"
Private CountAct As Long

Private Const MSKDATE_FR = 0
Private Const mskDate_To = 1

Private Enum GCOL
   C_ORG_ID = 0
   C_BUDGET_YEAR
   C_RETURN_NO
   C_TOTAL_AMT
   C_TRANSFER_DATE
   C_TRANSFER_REF_NO
   C_STAGE
   C_RETURN_ID
   C_COUNT
End Enum

Private GlobalOrgID As String

Private mReturnID As String
Private mSelected As Boolean
Private mFromSearch As Boolean

Private mCGridEX As CGridEX
Private mCArray As CgrdArray

Private mCOrg As clsOrg

Dim blnEOF As Boolean

Public Property Get P_RETURN_ID() As String
On Error GoTo ErrHandle
   P_RETURN_ID = mReturnID
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_P_RETURN_ID")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Property

Public Property Get P_SELECTED() As Boolean
On Error GoTo ErrHandle
   P_SELECTED = mSelected
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_P_SELECTED")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Property

Public Property Let FromSearch(FRSearch As Boolean)
On Error GoTo ErrHandle
   mFromSearch = FRSearch
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_FromSearch")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Property

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray
m_TotalWidth = 35
   Call Grid_Init_Default(grdData, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ORG_ID", 1, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบประมาณ", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ครั้งที่", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 6, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่บันทึกโอนเงิน", 6, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่อ้างอิงตามระบบ GFMIS", 10, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นตอน", 6, jgexAlignCenter)
   
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   Call mCArray.init(GCOL.C_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)
   
   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function InitCtrlProperty()
On Error GoTo ErrHandle
Dim TabIndex As Integer

   Call SetCtrlProperty(mskOrgCode, TabIndex)
   Call SetCtrlProperty(cmdFind, TabIndex)
   Call SetSmartTextBoxProperty(txtOrgName, TabIndex, True)
   
   Call SetCtrlProperty(cboBudgetYear, TabIndex)
   
   Call SetCtrlProperty(mskDate(IDX.I_FR), TabIndex)
   Call SetCtrlProperty(mskDate(IDX.I_TO), TabIndex)
   
   Call SetCtrlProperty(optDraft, TabIndex)
   Call SetCtrlProperty(optCenterSent, TabIndex)
   Call SetCtrlProperty(optAll, TabIndex)
   
   Call SetCtrlProperty(cmdSearch, TabIndex)
   Call SetCtrlProperty(cmdClearCond, TabIndex)
   
   Call SetCtrlProperty(grdData, TabIndex)
   
   Call SetCtrlProperty(cmdChoose, TabIndex)
   Call SetCtrlProperty(cmdExit, TabIndex)
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCtrlProperty")
   Err.Raise gErrhandler.LastErrNo, "InitCtrlProperty", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim WhichError As Enum_ErrorType
ValidateData = False

   If mskOrgCode.text = gConstOrgAddressFormat Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblOrg.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If mskOrgCode.Visible = True And mskOrgCode.Enabled = True Then
         mskOrgCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   Else
      If Not GetOrg_Acc(mCOrg, mskOrgCode) Then GoTo BEFORE_EXIT
      txtOrgName.text = mCOrg.Org_Name
   End If
   
   If cboBudgetYear.text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblBudgetYear.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboBudgetYear.Visible = True And cboBudgetYear.Enabled = True Then
         cboBudgetYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_FromTo_Ex(mskDate(IDX.I_FR), mskDate(IDX.I_TO), lblDateReturnFrom.Caption, _
                                    lblDateReturnTo.Caption, False, , , WhichError) Then
      Select Case WhichError
         Case ERR_TYPE_FROM
            Call GetResMsg(0, GetMsg(Missing_Data, lblDateReturnFrom.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If mskDate(IDX.I_FR).Visible = True And mskDate(IDX.I_FR).Enabled = True Then
               mskDate(IDX.I_FR).SetFocus
            End If
            GoTo BEFORE_EXIT
         Case ERR_TYPE_TO
            Call GetResMsg(0, GetMsg(Missing_Data, lblDateReturnTo.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If mskDate(IDX.I_TO).Visible = True And mskDate(IDX.I_TO).Enabled = True Then
               mskDate(IDX.I_TO).SetFocus
            End If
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
Dim Rowcount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim pCode As String
Dim pMsg As String

Dim sServiceName As String
Dim cls As clsPipeData

Dim sOrgId As String
Dim sBudgetYear As String
Dim sTransDateFrom As String
Dim sTransDateTo As String

Dim sStage As String
   
   LoadData = False
   mCArray.Clear

   sServiceName = "A1_LstReturnBudget"
   sOrgId = mCOrg.ORG_ID
   sBudgetYear = cboBudgetYear.text
   sTransDateFrom = IIf(mskDate(MSKDATE_FR).text <> gConstMskDate, DateDMY2YMD(mskDate(MSKDATE_FR).text), "")
   sTransDateTo = IIf(mskDate(mskDate_To).text <> gConstMskDate, DateDMY2YMD(mskDate(mskDate_To).text), "")

   If optDraft.value = True Then
      sStage = "D"
   ElseIf optCenterSent.value = True Then
      sStage = "S"
   ElseIf optAll.value = True Then
      sStage = ""
   End If
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", sOrgId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_YEAR", sBudgetYear) Then GoTo BEFORE_EXIT
   
   If Len(Trim$(sTransDateFrom)) > 0 Then
      If Not SASDAddVar(gSaSc, lngSin, "TRANSFER_DATE_FR", sTransDateFrom) Then GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(sTransDateTo)) > 0 Then
      If Not SASDAddVar(gSaSc, lngSin, "TRANSFER_DATE_TO", sTransDateTo) Then GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(sStage)) > 0 Then
      If Not SASDAddVar(gSaSc, lngSin, "STAGE", sStage) Then GoTo BEFORE_EXIT
   End If
   
   If Not modUtil.CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   Rowcount = val(SASDGetValue(gSaSc, lngSout, row_count))
   
   Set cls = New clsPipeData
   Call cls.init(gSaSc, columnpipe, Rowcount, GCOL.C_COUNT, lngSout)

   Call cls.SetValue(GCOL.C_RETURN_ID, "RETURN_ID")
   Call cls.SetValue(GCOL.C_ORG_ID, "ORG_ID")
   Call cls.SetValue(GCOL.C_BUDGET_YEAR, "BUDGET_YEAR")
   Call cls.SetValue(GCOL.C_RETURN_NO, "RETURN_NO")
   Call cls.SetValue(GCOL.C_TOTAL_AMT, "TOTAL_AMT")
   Call cls.SetValue(GCOL.C_TRANSFER_DATE, "TRANSFER_DATE")
   Call cls.SetValue(GCOL.C_TRANSFER_REF_NO, "TRANSFER_REF_NO")
   Call cls.SetValue(GCOL.C_STAGE, "STAGE")
   
   ReDim pData(GCOL.C_COUNT) As String
   
      For i = 0 To Rowcount - 1
      
      pData(GCOL.C_RETURN_ID) = cls.GetValue(GCOL.C_RETURN_ID)
      pData(GCOL.C_ORG_ID) = cls.GetValue(GCOL.C_ORG_ID)
      pData(GCOL.C_BUDGET_YEAR) = ThaiDate(cls.GetValue(GCOL.C_BUDGET_YEAR))
      pData(GCOL.C_RETURN_NO) = cls.GetValue(GCOL.C_RETURN_NO)
      pData(GCOL.C_TOTAL_AMT) = Format_Number(cls.GetValue(GCOL.C_TOTAL_AMT), , True)
      pData(GCOL.C_TRANSFER_DATE) = ThaiDate(cls.GetValue(GCOL.C_TRANSFER_DATE))
      pData(GCOL.C_TRANSFER_REF_NO) = cls.GetValue(GCOL.C_TRANSFER_REF_NO)
      pData(GCOL.C_STAGE) = cls.GetValue(GCOL.C_STAGE)
      
      If pData(GCOL.C_STAGE) = CONST_STAGE_DRAFT_DOCUMENT Then
         pData(GCOL.C_STAGE) = CONST_TEXT_DOC_STAGE_D
      ElseIf pData(GCOL.C_STAGE) = CONST_STAGE_SENT_TO_CENTER Then
         pData(GCOL.C_STAGE) = CONST_TEXT_DOC_STAGE_S
      ElseIf pData(GCOL.C_STAGE) = CONST_STAGE_CENTER_RECIEVED Then
         pData(GCOL.C_STAGE) = CONST_TEXT_DOC_STAGE_R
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

Dim obj As control

   For Each obj In Me.Controls
      If obj.Enabled <> False Then
         If TypeOf obj Is SmartTextBox Then
            obj.text = ""
         ElseIf TypeOf obj Is ComboBox Then
            obj.listindex = -1
         End If
      End If
   Next obj
   
   optAll.value = True
   mskDate(0).text = gConstMskDate
   mskDate(1).text = gConstMskDate
   
   If cboBudgetYear.ListCount > 0 Then
      cboBudgetYear.listindex = 0
   Else
      cboBudgetYear.listindex = -1
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub cboBudgetYear_Change()
On Error GoTo ErrHandle
   
   mCArray.Clear
   mCGridEX.Rebind

   cmdChoose.Enabled = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboBudgetYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboBudgetYear_Click()
On Error GoTo ErrHandle

   mCArray.Clear
   mCGridEX.Rebind

   cmdChoose.Enabled = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboBudgetYear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'################### EVENT ZONE ###################

Private Sub cmdClearCond_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearField

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdClearCond_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCalen_Click(index As Integer)
On Error GoTo ErrHandle

   Call ClickCalendar(mskDate(index))
   If Not mLock Is Nothing Then mLock.UnlockUI
   If mskDate(index).Enabled Then mskDate(index).SetFocus

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCalen_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDetail_Click()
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

   If Not OnCmdOrgClick(mskOrgCode, txtOrgName, mCOrg) Then GoTo BEFORE_EXIT
   
   If Not LoadDataCBO_BudgetYear(cboBudgetYear, B_BRANCH_BUDGET, mCOrg.ORG_ID) Then GoTo BEFORE_EXIT
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdFind_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdFind_Click", gErrhandler.LastErrMsg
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
   
   Me.tag = SCREEN_ID
   Me.Caption = SetFormCaption(TITLE_NAME, SCREEN_ID)

   cmdChoose.Enabled = False
   
   Call InitForm_Style(Me, True, True)
   Call InitGrid
   Call InitCtrlProperty
   Call LoadP2PicCalen(cmdCalen(IDX.I_FR), cmdCalen(IDX.I_TO))
   Call LoadDataCBO_BudgetYear(cboBudgetYear, B_BRANCH_BUDGET, gUser.ORG_ID)

   mCOrg.ORG_ID = gUser.ORG_ID
   mskOrgCode.text = Format_OrgAddress(gUser.ORG_FULLCODE)
   txtOrgName.text = gUser.Org_Name
   
   If Not mFromSearch And gUser.ORG_CENTER <> "Y" Then
      mskOrgCode.Enabled = False
      cmdFind.Enabled = False
   End If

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
   Set frmACCS110s = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'####################### EVENT CHOOSE DATA ########################

Private Sub cmdChoose_Click()
On Error GoTo ErrHandle
Dim grdRow As Long

   grdRow = grdData.row
   mReturnID = mCArray(grdRow, GCOL.C_RETURN_ID)
   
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

Private Sub grdData_DblClick()
On Error GoTo ErrHandle
Dim grdRow As Long

   grdRow = grdData.row
   mReturnID = mCArray(grdRow, GCOL.C_RETURN_ID)
   
   mSelected = True
   Call DoExit
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_Change(index As Integer)
On Error GoTo ErrHandle

   mCArray.Clear
   mCGridEX.Rebind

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

Private Sub mskOrgCode_Change()
On Error GoTo ErrHandle
   
   Set mCOrg = New clsOrg
   mCArray.Clear
   mCGridEX.Rebind
   
   txtOrgName.text = ""

   cmdChoose.Enabled = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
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

'##################### END EVENT CHOOSE DATA ######################

Private Sub mskOrgCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT

   If mskOrgCode.text <> gConstOrgAddressFormat Then
      If Not GetOrg_Acc(mCOrg, mskOrgCode) Then GoTo BEFORE_EXIT
      txtOrgName.text = mCOrg.Org_Name
   End If
   
   If Not LoadDataCBO_BudgetYear(cboBudgetYear, B_BRANCH_BUDGET, mCOrg.ORG_ID) Then GoTo BEFORE_EXIT
   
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

Private Sub optAll_Click()
On Error GoTo ErrHandle
   mCArray.Clear
   mCGridEX.Rebind
   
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

Private Sub optCenterSent_Click()
On Error GoTo ErrHandle
   mCArray.Clear
   mCGridEX.Rebind
   
   cmdChoose.Enabled = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optCenterSent_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optDraft_Click()
On Error GoTo ErrHandle
   mCArray.Clear
   mCGridEX.Rebind
   
   cmdChoose.Enabled = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optDraft_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
