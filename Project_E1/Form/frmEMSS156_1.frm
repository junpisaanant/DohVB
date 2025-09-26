VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS156_1 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   6600
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   10530
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6600
   ScaleWidth      =   10530
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   9120
      TabIndex        =   7
      Top             =   6120
      Width           =   1230
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Enabled         =   0   'False
      Height          =   375
      Left            =   120
      TabIndex        =   6
      Top             =   6120
      Width           =   1230
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1095
      Left            =   120
      TabIndex        =   8
      Top             =   0
      Width           =   10275
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   1
         Left            =   5295
         Style           =   1  'Graphical
         TabIndex        =   10
         TabStop         =   0   'False
         Top             =   600
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   2790
         Style           =   1  'Graphical
         TabIndex        =   9
         TabStop         =   0   'False
         Top             =   600
         Width           =   375
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   8805
         TabIndex        =   3
         Top             =   240
         Width           =   1335
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   8805
         TabIndex        =   4
         Top             =   600
         Width           =   1335
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   0
         Left            =   1680
         TabIndex        =   1
         Top             =   600
         Width           =   1035
         _ExtentX        =   1826
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtDocNo 
         Height          =   315
         Left            =   1680
         TabIndex        =   0
         Top             =   240
         Width           =   1875
         _ExtentX        =   3307
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   40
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   1
         Left            =   4215
         TabIndex        =   2
         Top             =   600
         Width           =   1035
         _ExtentX        =   1826
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3960
         TabIndex        =   13
         Top             =   600
         Width           =   180
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่จัดทำ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   930
         TabIndex        =   12
         Top             =   600
         Width           =   690
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่จัดทำ"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   0
         Left            =   885
         TabIndex        =   11
         Top             =   300
         Width           =   735
      End
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4965
      Left            =   120
      TabIndex        =   5
      Top             =   1110
      Width           =   10275
      _ExtentX        =   18124
      _ExtentY        =   8758
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      HideSelection   =   2
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      AllowEdit       =   0   'False
      BorderStyle     =   2
      GroupByBoxVisible=   0   'False
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS156_1.frx":0000
      FormatStyle(2)  =   "frmEMSS156_1.frx":015C
      FormatStyle(3)  =   "frmEMSS156_1.frx":020C
      FormatStyle(4)  =   "frmEMSS156_1.frx":02C0
      FormatStyle(5)  =   "frmEMSS156_1.frx":0398
      FormatStyle(6)  =   "frmEMSS156_1.frx":0450
      ImageCount      =   0
      PrinterProperties=   "frmEMSS156_1.frx":0530
   End
End
Attribute VB_Name = "frmEMSS156_1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Const TITLE_NAME = "ค้นหาข้อมูลการแก้ไขสัญญา/หนังสืออนุมัติรับบริจาค"
Private Const MODULE_NAME = "frmEMSS156_1"
Private Const SCREEN_ID = "EMSS156_1"

Private mArray As CgrdArray
Private mGridEX As CGridEX
Private mLock As clsLockUI
Private m_Cancel As Boolean
Private Const CONST_COL_COUNT = 10
Private Const CONST_COL_SEQ = 0
Private Const CONST_COL_DOC_NO = 1
Private Const CONST_COL_DOC_DATE = 2
Private Const CONST_COL_EQ_CON_NO = 3
Private Const CONST_COL_RECEIPT_ORDER = 4
Private Const CONST_COL_EQ_TYPE_CODE = 5
Private Const CONST_COL_EQUIP_TYPE_NAME = 6
Private Const CONST_COL_QUANTITY = 7
Private Const CONST_COL_DOC_STATUS = 8
Private Const CONST_COL_ADJ_EQ_CON_ID = 9

Private BUDGET_EQUIP_TYPE As String
Private mOrgId As String
Private mADJID As String

Public Property Get Cancel() As Boolean
      Cancel = m_Cancel
End Property
Public Property Get ADJ_ID() As String
      ADJ_ID = mADJID
End Property



Private Sub initGrid()
On Error GoTo ErrHandle
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn

   Dim m_TotalWidth As Long


   Call modUtil.Grid_Init_Default(grdData, False, True, False)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่จัดทำ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่สัญญา/หนังสืออนุมัติรับบริจาค", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ครั้งที่ตรวจรับ", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสเครื่องจักรกล", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทเครื่องจักรกล", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะการปรับปรุง", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ADJ_ID", 0, jgexAlignLeft, , , False)
   m_TotalWidth = 26

   Call modUtil.CrateGrid(grdData, m_GXColumns, m_TotalWidth, 0)
   Call mArray.init(CONST_COL_COUNT)
   Call mGridEX.InitObject(grdData, mArray, , False)
   
   grdData.Columns(CONST_COL_SEQ + 1).Width = 795
   grdData.Columns(CONST_COL_DOC_NO + 1).Width = 2220
   grdData.Columns(CONST_COL_DOC_DATE + 1).Width = 1215
   grdData.Columns(CONST_COL_EQ_CON_NO + 1).Width = 2610
   grdData.Columns(CONST_COL_RECEIPT_ORDER + 1).Width = 1185
   grdData.Columns(CONST_COL_EQ_TYPE_CODE + 1).Width = 1335
   grdData.Columns(CONST_COL_EQUIP_TYPE_NAME + 1).Width = 3500
   grdData.Columns(CONST_COL_QUANTITY + 1).Width = 795
   grdData.Columns(CONST_COL_DOC_STATUS + 1).Width = 2000


   mGridEX.AutoSortColumn = False
   mGridEX.NotColumnResize = True
   grdData.AllowEdit = False
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub cmdChoose_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   m_Cancel = False
   mADJID = grdData.value(CONST_COL_ADJ_EQ_CON_ID + 1)
   Me.Hide
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdChoose_Click")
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
   
   txtDocNo.Text = ""
   mskDate(0).Text = ClearMskEd(mskDate(0))
   mskDate(1).Text = ClearMskEd(mskDate(1))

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

Private Sub cmdClose_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   m_Cancel = True
   Me.Hide
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClose_Click")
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

   Call ClickCalendar(mskDate(Index))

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


Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not LoadData Then
      mArray.Clear
      mGridEX.Rebind
      cmdChoose.enabled = False
      mLock.UnlockUI
      txtDocNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   cmdChoose.enabled = True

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

Private Sub Form_Load()
On Error GoTo ErrHandle
  Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call InitForm_Style(Me, True, True, True)

   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   Set mGridEX = New CGridEX
   Set mArray = New CgrdArray

   Call initGrid
   cmdChoose.enabled = False
   m_Cancel = True
   BUDGET_EQUIP_TYPE = gSelectBudget
   With cmdDate
      .Item(0).Picture = LoadResPicture("CALENDAR", 0)
      .Item(1).Picture = LoadResPicture("CALENDAR", 0)
   End With
   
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



Private Sub grdData_DblClick()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   m_Cancel = False
   mADJID = grdData.value(CONST_COL_ADJ_EQ_CON_ID + 1)
   Me.Hide
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle
   ClearGrid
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

Private Sub ClearGrid()
On Error GoTo ErrHandle
   
   mArray.Clear
   mGridEX.Rebind
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo_Change()
On Error GoTo ErrHandle
   ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   Dim orgCode As String
   Dim orgSubCode As String
   Dim orgName As String
   Dim orgId As String
   
   ValidateData = False

   
   If Trim$(txtDocNo.Text) = "" And mskDate(0).Text = gConstMskDate _
      And mskDate(1).Text = gConstMskDate Then
      Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtDocNo.SetFocus
      GoTo BEFORE_EXIT
   End If

   If mskDate(0).Text <> gConstMskDate Then
      If Not Validate_Date_MaskEd(mskDate(0), "วันที่ตรวจรับจาก", True) Then
         mLock.UnlockUI
         mskDate(0).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   If mskDate(1).Text <> gConstMskDate Then
      If Not Validate_Date_MaskEd(mskDate(1), "วันที่ตรวจรับถึง", True) Then
         mLock.UnlockUI
         mskDate(1).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

   If Not CheckDateFromTo(mskDate(0).Text, mskDate(1), "วันที่ตรวจรับจาก", "วันที่ตรวจรับถึง") Then
      mLock.UnlockUI
      If mskDate(0).enabled Then
         mskDate(0).SetFocus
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

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim pData() As String
Dim sDocNo As String, sDocNo_like As String
Dim sDateFrom As String
Dim sDateTo As String
Dim cls As clsPipeData
Dim i As Long

   LoadData = False

   mArray.Clear
   mGridEX.Rebind
   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT


   sDocNo = ReplaceStarWithPercent(Trim$(txtDocNo.Text), sDocNo_like)
   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO_LIKE", sDocNo_like) Then GoTo BEFORE_EXIT
   If Trim$(txtDocNo.Text) <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", sDocNo) Then GoTo BEFORE_EXIT
   End If

   If mskDate(0).Text <> gConstMskDate Then
      sDateFrom = DateDMY2YMD(Trim$(mskDate(0).Text))
      If Not SASDAddVar(gSaSc, pSASD, "RECEIPT_DATE_FROM", sDateFrom) Then GoTo BEFORE_EXIT
   End If

   If mskDate(1).Text <> gConstMskDate Then
      sDateTo = DateDMY2YMD(Trim$(mskDate(1).Text))
      If Not SASDAddVar(gSaSc, pSASD, "RECEIPT_DATE_TO", sDateTo) Then GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT


   If Not CallService(gSaSc, "E1_SrhAdjEquipCon", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
    If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   'Output Data
   sData = SASDGetValue(gSaSc, rcode, "ROW_COUNT")
   Rowcount = val(sData)

   Set cls = New clsPipeData

   If Not cls.init(gSaSc, ColumnPipe, Rowcount, CONST_COL_COUNT, rcode) Then GoTo BEFORE_EXIT

   Call cls.SetValue(CONST_COL_ADJ_EQ_CON_ID, "ADJ_EQ_CON_ID")
   Call cls.SetValue(CONST_COL_DOC_NO, "DOC_NO")
   Call cls.SetValue(CONST_COL_DOC_DATE, "DOC_DATE")
   Call cls.SetValue(CONST_COL_EQ_CON_NO, "EQ_CON_NO")
   Call cls.SetValue(CONST_COL_RECEIPT_ORDER, "RECEIPT_ORDER")

   Call cls.SetValue(CONST_COL_EQ_TYPE_CODE, "EQ_TYPE_CODE")
   Call cls.SetValue(CONST_COL_EQUIP_TYPE_NAME, "EQUIP_TYPE_NAME")
   Call cls.SetValue(CONST_COL_QUANTITY, "QUANTITY")
   Call cls.SetValue(CONST_COL_DOC_STATUS, "DOC_STATUS")

   ReDim pData(CONST_COL_COUNT - 1) As String

   For i = 0 To Rowcount - 1
      pData(CONST_COL_SEQ) = i + 1

      pData(CONST_COL_ADJ_EQ_CON_ID) = cls.GetValue(CONST_COL_ADJ_EQ_CON_ID)
      pData(CONST_COL_DOC_NO) = cls.GetValue(CONST_COL_DOC_NO)
      pData(CONST_COL_DOC_DATE) = ThaiDate(cls.GetValue(CONST_COL_DOC_DATE))
      pData(CONST_COL_EQ_CON_NO) = cls.GetValue(CONST_COL_EQ_CON_NO)
      pData(CONST_COL_RECEIPT_ORDER) = cls.GetValue(CONST_COL_RECEIPT_ORDER)
      pData(CONST_COL_EQ_TYPE_CODE) = cls.GetValue(CONST_COL_EQ_TYPE_CODE)
      pData(CONST_COL_EQUIP_TYPE_NAME) = cls.GetValue(CONST_COL_EQUIP_TYPE_NAME)
      pData(CONST_COL_QUANTITY) = Format_Number(cls.GetValue(CONST_COL_QUANTITY), 0)
      pData(CONST_COL_DOC_STATUS) = cls.GetValue(CONST_COL_DOC_STATUS)

      Select Case pData(CONST_COL_DOC_STATUS)
         Case ADJ_DOC_STATUS_C: pData(CONST_COL_DOC_STATUS) = ADJ_STATUS_C
         Case ADJ_DOC_STATUS_O: pData(CONST_COL_DOC_STATUS) = ADJ_STATUS_O
         Case ADJ_DOC_STATUS_S: pData(CONST_COL_DOC_STATUS) = ADJ_STATUS_S
         Case ADJ_DOC_STATUS_N: pData(CONST_COL_DOC_STATUS) = ADJ_STATUS_N
         Case ADJ_DOC_STATUS_U: pData(CONST_COL_DOC_STATUS) = ADJ_STATUS_U
      End Select
      mArray.Add pData
   Next i

   mGridEX.Rebind
   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function
