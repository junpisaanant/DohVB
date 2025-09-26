VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS127 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   6630
   ClientLeft      =   105
   ClientTop       =   675
   ClientWidth     =   10755
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6630
   ScaleWidth      =   10755
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1155
      Left            =   90
      TabIndex        =   10
      Top             =   90
      Width           =   10590
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   9105
         TabIndex        =   6
         Top             =   600
         Width           =   1335
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   9105
         TabIndex        =   5
         Top             =   240
         Width           =   1335
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   2790
         Style           =   1  'Graphical
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   675
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   1
         Left            =   5295
         Style           =   1  'Graphical
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   675
         Width           =   375
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   0
         Left            =   1710
         TabIndex        =   1
         Top             =   675
         Width           =   1035
         _ExtentX        =   1826
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtCon_no 
         Height          =   315
         Left            =   1710
         TabIndex        =   0
         Top             =   270
         Width           =   1815
         _ExtentX        =   3201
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
         TabIndex        =   3
         Top             =   675
         Width           =   1035
         _ExtentX        =   1826
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่สัญญา"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   825
         TabIndex        =   13
         Top             =   330
         Width           =   795
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ตรวจรับ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   735
         TabIndex        =   12
         Top             =   690
         Width           =   885
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3960
         TabIndex        =   11
         Top             =   720
         Width           =   180
      End
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   90
      TabIndex        =   8
      Top             =   6210
      Width           =   1230
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   9435
      TabIndex        =   9
      Top             =   6210
      Width           =   1230
   End
   Begin GridEX20.GridEX GridCon_Detail 
      Height          =   4815
      Left            =   90
      TabIndex        =   7
      Top             =   1350
      Width           =   10575
      _ExtentX        =   18653
      _ExtentY        =   8493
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
      ColumnsCount    =   5
      Column(1)       =   "frmEMSS127.frx":0000
      Column(2)       =   "frmEMSS127.frx":0160
      Column(3)       =   "frmEMSS127.frx":02A8
      Column(4)       =   "frmEMSS127.frx":03F4
      Column(5)       =   "frmEMSS127.frx":0514
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS127.frx":0650
      FormatStyle(2)  =   "frmEMSS127.frx":07AC
      FormatStyle(3)  =   "frmEMSS127.frx":085C
      FormatStyle(4)  =   "frmEMSS127.frx":0910
      FormatStyle(5)  =   "frmEMSS127.frx":09E8
      FormatStyle(6)  =   "frmEMSS127.frx":0AA0
      ImageCount      =   0
      PrinterProperties=   "frmEMSS127.frx":0B80
   End
End
Attribute VB_Name = "frmEMSS127"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS127"
Private Const SCREEN_ID = "EMSS127"
Private Const TITLE_NAME = "ข้อมูลสัญญา / การบริจาค"
Private mGridEX As CGridEX
Private mArray As CgrdArray
Private BUDGET_EQUIP_TYPE As String
Private Const CONST_COL_COUNT = 9
Private Const CONST_EQ_CON_NO = 0
Private Const CONST_RECEIPT_ORDER = 1
Private Const CONST_EQ_TYPE_NAME = 2
Private Const CONST_RECEIPT_DATE = 3
Private Const CONST_ENG_NAME = 4
Private Const CONST_QUANTITY = 5
Private Const CONST_REC_QTY = 6
Private Const CONST_EQ_CON_ID = 7
Private Const CONST_EQ_TYPE_CODE = 8

   
   
Private m_Cancel As Boolean
Private mCon_id As String
Private mCon_no As String
Private mBUDGET_EQUIP_TYPE As String

Public Property Get SelectCancel() As Boolean
On Error GoTo ErrHandle
   
   SelectCancel = m_Cancel

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_SelectCancel")
   Err.Raise gErrhandler.LastErrNo, "PropGet_SelectCancel", gErrhandler.LastErrMsg
End Property
Public Property Get gCONNO() As String
On Error GoTo ErrHandle
gCONNO = mCon_no
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_gCONNO")
   Err.Raise gErrhandler.LastErrNo, "PropGet_gCONNO", gErrhandler.LastErrMsg
End Property
Public Property Get gCONID() As String
On Error GoTo ErrHandle
   
   gCONID = mCon_id

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_gCONID")
   Err.Raise gErrhandler.LastErrNo, "PropGet_gCONID", gErrhandler.LastErrMsg
End Property

Public Property Get gBUDGET_EQUIP_TYPE() As String
On Error GoTo ErrHandle
   
   gBUDGET_EQUIP_TYPE = mBUDGET_EQUIP_TYPE

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_gBUDGET_EQUIP_TYPE")
   Err.Raise gErrhandler.LastErrNo, "PropGet_gBUDGET_EQUIP_TYPE", gErrhandler.LastErrMsg
End Property

Public Property Let gBUDGET_EQUIP_TYPE(ByVal pData As String)
On Error GoTo ErrHandle
   
   mBUDGET_EQUIP_TYPE = pData

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_gBUDGET_EQUIP_TYPE")
   Err.Raise gErrhandler.LastErrNo, "PropLet_gBUDGET_EQUIP_TYPE", gErrhandler.LastErrMsg
End Property

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearField
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdChoose_Click()
On Error GoTo ErrHandle


   If Not MyChooseClick Then GoTo BEFORE_EXIT
'   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdChoose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub cmdClose_Click()
On Error GoTo ErrHandle
   
   m_Cancel = True
   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClose_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdClose_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdDate_Click(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate(index))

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
      txtCon_no.SetFocus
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
   mBUDGET_EQUIP_TYPE = ""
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
Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
            
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
      If TypeOf obj Is MaskEdBox Then
         If obj.Name = mskDate(0).Name Or obj.Name = mskDate(1).Name Then
            obj.Text = gConstMskDate
         End If
      End If
   Next
   
   mArray.Clear
   mGridEX.Rebind
   cmdChoose.enabled = False
   mLock.UnlockUI
   txtCon_no.SetFocus

Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set mLock = Nothing
   Set mGridEX = Nothing
   Set mArray = Nothing
   Set frmEMSS127 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Sub GridCon_Detail_DblClick()
On Error GoTo ErrHandle


   If Not MyChooseClick Then GoTo BEFORE_EXIT


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridCon_Detail_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

   Call Grid_Init_Default(GridCon_Detail, False, True, False)
   
   'Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่สัญญา", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ครั้งที่ตรวจรับ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสเครื่องจักรกล", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ตรวจรับ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทเงิน", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "บันทึกแล้ว", 1, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "EQ_TYPE_CODE", 1, jgexAlignRight, , , False)
   
   
   m_TotalWidth = 14
   
   Call CrateGrid(GridCon_Detail, m_GXColumns, m_TotalWidth, 450)
   
   Call mArray.init(CONST_COL_COUNT)
   Call mGridEX.InitObject(GridCon_Detail, mArray, , False)
'
'   'mGridEX.ColumnFormat(CONST_EQ_CON_ID + 1) = cfNone
'   mGridEX.ColumnFormat(CONST_EQ_CON_NO + 1) = cfNone
'   mGridEX.ColumnFormat(CONST_RECEIPT_DATE + 1) = cfNone
'   mGridEX.ColumnFormat(CONST_ENG_NAME + 1) = cfNone
'   mGridEX.ColumnFormat(CONST_QUANTITY + 1) = cfNone


   GridCon_Detail.Columns(CONST_EQ_CON_NO + 1).Width = 2800
   GridCon_Detail.Columns(CONST_RECEIPT_ORDER + 1).Width = 1230
   GridCon_Detail.Columns(CONST_EQ_TYPE_NAME + 1).Width = 2950
   GridCon_Detail.Columns(CONST_RECEIPT_DATE + 1).Width = 1365
   GridCon_Detail.Columns(CONST_ENG_NAME + 1).Width = 1905
   GridCon_Detail.Columns(CONST_QUANTITY + 1).Width = 975
   GridCon_Detail.Columns(CONST_EQ_CON_ID + 1).Width = 1050
   
   
   mGridEX.AutoSortColumn = False
   mGridEX.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function MyChooseClick() As Boolean
On Error GoTo ErrHandle

   MyChooseClick = False
   
   If mArray.ItemCount <> 0 Then
      mCon_id = mArray.data(GridCon_Detail.RowIndex(GridCon_Detail.row), CONST_EQ_CON_ID)
      mCon_no = mArray.data(GridCon_Detail.RowIndex(GridCon_Detail.row), CONST_EQ_CON_NO)
      m_Cancel = False
'      Unload Me
      Me.Hide
   End If

   MyChooseClick = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyChooseClick")
   Err.Raise gErrhandler.LastErrNo, "MyChooseClick", gErrhandler.LastErrMsg
End Function

Private Sub GridCon_Detail_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle


   If KeyCode = 13 Then
      If mArray.ItemCount <> 0 Then
         mCon_id = mArray.data(GridCon_Detail.RowIndex(GridCon_Detail.row), CONST_EQ_CON_ID)
         
         m_Cancel = False
'         Unload Me
         Me.Hide
      End If
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridCon_Detail_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False

   
   If Trim$(txtCon_no.Text) = "" And mskDate(0).Text = gConstMskDate _
      And mskDate(1).Text = gConstMskDate Then
      Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtCon_no.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not Validate_Date(mskDate(0), False, , "วันที่ตรวจรับจาก", , False) Then
      mLock.UnlockUI
      mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(1), False, , "วันที่ตรวจรับถึง", , False) Then
      mLock.UnlockUI
      mskDate(1).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateDateFromTo(mskDate(0).Text, mskDate(1).Text, "วันที่ตรวจรับจาก", "วันที่ตรวจรับถึง", False) Then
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
Dim sCon_no As String, sCon_no_like As String
Dim sDateFrom As String
Dim sDateTo As String
Dim cls As clsPipeData
Dim i As Long

   LoadData = False

   mArray.Clear
   mGridEX.Rebind
   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   sCon_no = ReplaceStarWithPercent(Trim$(txtCon_no.Text), sCon_no_like)
   If Not SASDAddVar(gSaSc, pSASD, "EQ_CON_NO_LIKE", sCon_no_like) Then GoTo BEFORE_EXIT
   If Trim$(txtCon_no.Text) <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "EQ_CON_NO", sCon_no) Then GoTo BEFORE_EXIT
   End If
   
   If mskDate(0).Text <> gConstMskDate Then
      sDateFrom = DateDMY2YMD(Trim$(mskDate(0).Text))
      If Not SASDAddVar(gSaSc, pSASD, "S_RECEIPT_DATE", sDateFrom) Then GoTo BEFORE_EXIT
   End If
   
   If mskDate(1).Text <> gConstMskDate Then
      sDateTo = DateDMY2YMD(Trim$(mskDate(1).Text))
      If Not SASDAddVar(gSaSc, pSASD, "E_RECEIPT_DATE", sDateTo) Then GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtCon_no.Text) <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "EQ_CON_NO", sCon_no) Then GoTo BEFORE_EXIT
   End If
   
   If Trim$(mBUDGET_EQUIP_TYPE) <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", mBUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   End If

   If Not CallService(gSaSc, "E1_LstEquipConNum", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
    If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   'Output Data
   sData = SASDGetValue(gSaSc, rcode, "ROW_COUNT")
   Rowcount = val(sData)
   
   Set cls = New clsPipeData
   
   If Not cls.init(gSaSc, ColumnPipe, Rowcount, CONST_COL_COUNT, rcode) Then GoTo BEFORE_EXIT
   

   Call cls.SetValue(CONST_EQ_CON_ID, "EQ_CON_ID")
   Call cls.SetValue(CONST_EQ_CON_NO, "EQ_CON_NO")
   Call cls.SetValue(CONST_RECEIPT_DATE, "RECEIPT_DATE")
   Call cls.SetValue(CONST_ENG_NAME, "BUDGET_EQUIP_TYPE_DESC")
   Call cls.SetValue(CONST_QUANTITY, "QUANTITY")
   Call cls.SetValue(CONST_EQ_TYPE_NAME, "EQ_TYPE_NAME")
   Call cls.SetValue(CONST_RECEIPT_ORDER, "RECEIPT_ORDER")
   Call cls.SetValue(CONST_EQ_TYPE_CODE, "EQ_TYPE_CODE")
   Call cls.SetValue(CONST_REC_QTY, "REC_QTY")

   For i = 0 To Rowcount - 1
      ReDim pData(CONST_COL_COUNT - 1) As String
      pData(CONST_EQ_CON_NO) = cls.GetValue(CONST_EQ_CON_NO)
      pData(CONST_EQ_TYPE_NAME) = cls.GetValue(CONST_EQ_TYPE_NAME)
      pData(CONST_EQ_TYPE_CODE) = cls.GetValue(CONST_EQ_TYPE_CODE)
      pData(CONST_EQ_TYPE_NAME) = pData(CONST_EQ_TYPE_CODE) & " " & pData(CONST_EQ_TYPE_NAME)
      pData(CONST_RECEIPT_DATE) = ThaiDate(cls.GetValue(CONST_RECEIPT_DATE))
      pData(CONST_ENG_NAME) = cls.GetValue(CONST_ENG_NAME)
      pData(CONST_QUANTITY) = Format_Number(cls.GetValue(CONST_QUANTITY), 0)
      pData(CONST_REC_QTY) = Format_Number(cls.GetValue(CONST_REC_QTY), 0)
      pData(CONST_EQ_CON_ID) = cls.GetValue(CONST_EQ_CON_ID)
      pData(CONST_RECEIPT_ORDER) = cls.GetValue(CONST_RECEIPT_ORDER)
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

Private Sub mskDate_Change(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If mArray.ItemCount > 0 Then GoTo BEFORE_EXIT
   mArray.Clear
   mGridEX.Rebind
   cmdChoose.enabled = False
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_GotFocus(index As Integer)
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDate(index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtCon_no_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
      
   If mArray.ItemCount > 0 Then GoTo BEFORE_EXIT
   mArray.Clear
   mGridEX.Rebind
   cmdChoose.enabled = False
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtCon_no_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtCon_no_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtCon_no)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCon_no_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
