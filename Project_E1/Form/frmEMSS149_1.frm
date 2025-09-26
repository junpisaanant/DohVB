VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS149_1 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Form1"
   ClientHeight    =   5535
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   10635
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5535
   ScaleWidth      =   10635
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   135
      TabIndex        =   2
      Top             =   5115
      Width           =   1230
   End
   Begin VB.CommandButton cmdEnd 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   9270
      TabIndex        =   3
      Top             =   5115
      Width           =   1230
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4185
      Left            =   135
      TabIndex        =   1
      Top             =   840
      Width           =   10365
      _ExtentX        =   18283
      _ExtentY        =   7382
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
      RowHeaders      =   -1  'True
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS149_1.frx":0000
      FormatStyle(2)  =   "frmEMSS149_1.frx":015C
      FormatStyle(3)  =   "frmEMSS149_1.frx":020C
      FormatStyle(4)  =   "frmEMSS149_1.frx":02C0
      FormatStyle(5)  =   "frmEMSS149_1.frx":0398
      FormatStyle(6)  =   "frmEMSS149_1.frx":0450
      ImageCount      =   0
      PrinterProperties=   "frmEMSS149_1.frx":0530
   End
   Begin EMS.SmartTextBox txtOrg_id 
      Height          =   315
      Left            =   2280
      TabIndex        =   4
      TabStop         =   0   'False
      Top             =   120
      Width           =   915
      _ExtentX        =   1614
      _ExtentY        =   556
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
   Begin EMS.SmartTextBox txtOrg_Name 
      Height          =   315
      Left            =   3240
      TabIndex        =   5
      TabStop         =   0   'False
      Top             =   120
      Width           =   4215
      _ExtentX        =   7435
      _ExtentY        =   556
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
      Left            =   2280
      TabIndex        =   0
      Top             =   480
      Width           =   915
      _ExtentX        =   1614
      _ExtentY        =   556
      BorderStyle     =   0
      BorderColor     =   0
      DisableForeColor=   0
      InputStyle      =   1
      MaxValue        =   9999
      MaxLength       =   4
      ScrollBars      =   0
      TabOnEnter      =   0   'False
      Text            =   ""
      Id              =   ""
      FixLength       =   -1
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
   Begin VB.Label Label41 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "ปีงบประมาณ"
      ForeColor       =   &H000000FF&
      Height          =   255
      Left            =   1260
      TabIndex        =   7
      Top             =   510
      Width           =   990
   End
   Begin VB.Label Label2 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "ศูนย์เครื่องจักรกลต้นสังกัด"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   315
      TabIndex        =   6
      Top             =   120
      Width           =   1860
   End
End
Attribute VB_Name = "frmEMSS149_1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Const TITLE_NAME = "ค้นหาการตรวจสอบสภาพเครื่องจักรกลระหว่างปี"
Private Const MODULE_NAME = "frmEMSS149_1"
Private Const SCREEN_ID = "EMSS149_1"

Private Const CONST_COL_COUNT = 11
Private Const CONST_COL_SEQ = 0
Private Const CONST_COL_BUDGET_YEAR = 1
Private Const CONST_COL_AUDIT_NO = 2
Private Const CONST_COL_DOC_NO = 3
Private Const CONST_COL_DOC_DATE = 4
Private Const CONST_COL_AUDIT_DATE_FROM = 5
Private Const CONST_COL_AUDIT_DATE_TO = 6
Private Const CONST_COL_UPD_EQUIP_DATE = 7
Private Const CONST_COL_UPD_EQUIP_STATUS_DESC = 8
Private Const CONST_COL_AUDIT_ID = 9
Private Const CONST_COL_UPD_EQUIP_STATUS = 10
Private mDocNo As String

Private mLock As clsLockUI
Private mCArray As CgrdArray
Private mCGridEx As CGridEX
Private mOrgID As String

Private mCencel As Boolean

Public Property Get DocNO() As String
   DocNO = mDocNo
End Property
Public Property Get Cencel() As Boolean
   Cencel = mCencel
End Property


Private Sub cmdChoose_Click()
On Error GoTo ErrHandle
   
   mDocNo = grdData.value(CONST_COL_DOC_NO + 1)
   mCencel = False
   Me.Hide
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdChoose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEnd_Click()
On Error GoTo ErrHandle
   mCencel = True
   Me.Hide
Unload Me
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEnd_Click")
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
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   Call LoadDataOrg
   Call initGrid
   mCencel = True
   cmdChoose.enabled = False
   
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
Private Sub LoadDataOrg()
On Error GoTo ErrHandle
Dim sOrgCode As String
Dim sOrgSubCode As String
Dim sOrgName As String

   txtOrg_id.Text = gUser.Org_Code & "-" & gUser.Org_SubCode
   txtOrg_Name.Text = gUser.Org_Name
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataOrg")
   Err.Raise gErrhandler.LastErrNo, "LoadDataOrg", gErrhandler.LastErrMsg
End Sub
Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim cls As clsPipeData
Dim Colcount As Long
LoadData = False
   mCArray.Clear
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then
      GoTo BEFORE_EXIT
   End If


   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", txtYear.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, "E1_SrhEquipAuditBetween", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   sData = SASDGetValue(gSaSc, rcode, "ROW_COUNT")
   RowCount = val(sData)
   
   If RowCount < 1 Then GoTo BEFORE_EXIT
   Set cls = New clsPipeData
   If Not cls.init(gSaSc, ColumnPipe, RowCount, CONST_COL_COUNT, rcode) Then GoTo BEFORE_EXIT
  


   Call cls.SetValue(CONST_COL_AUDIT_ID, "AUDIT_ID")
   Call cls.SetValue(CONST_COL_BUDGET_YEAR, "BUDGET_YEAR")
   Call cls.SetValue(CONST_COL_AUDIT_NO, "AUDIT_NO")
   Call cls.SetValue(CONST_COL_DOC_NO, "DOC_NO")
   Call cls.SetValue(CONST_COL_DOC_DATE, "DOC_DATE")
   Call cls.SetValue(CONST_COL_AUDIT_DATE_FROM, "AUDIT_DATE_FROM")
   Call cls.SetValue(CONST_COL_AUDIT_DATE_TO, "AUDIT_DATE_TO")
   Call cls.SetValue(CONST_COL_UPD_EQUIP_STATUS, "UPD_EQUIP_STATUS")
   Call cls.SetValue(CONST_COL_UPD_EQUIP_DATE, "UPD_EQUIP_DATE")
   Call cls.SetValue(CONST_COL_UPD_EQUIP_STATUS_DESC, "UPD_EQUIP_STATUS_DESC")

   
   

   ReDim pData(CONST_COL_COUNT - 1) As String
 
   For i = 1 To RowCount
      pData(CONST_COL_SEQ) = i
      pData(CONST_COL_AUDIT_ID) = cls.GetValue(CONST_COL_AUDIT_ID)
      pData(CONST_COL_BUDGET_YEAR) = cls.GetValue(CONST_COL_BUDGET_YEAR)
      pData(CONST_COL_AUDIT_NO) = cls.GetValue(CONST_COL_AUDIT_NO)
      pData(CONST_COL_DOC_NO) = cls.GetValue(CONST_COL_DOC_NO)
      pData(CONST_COL_DOC_DATE) = ThaiDate(cls.GetValue(CONST_COL_DOC_DATE))
      pData(CONST_COL_AUDIT_DATE_FROM) = ThaiDate(cls.GetValue(CONST_COL_AUDIT_DATE_FROM))
      pData(CONST_COL_AUDIT_DATE_TO) = ThaiDate(cls.GetValue(CONST_COL_AUDIT_DATE_TO))
      pData(CONST_COL_UPD_EQUIP_STATUS) = cls.GetValue(CONST_COL_UPD_EQUIP_STATUS)
      pData(CONST_COL_UPD_EQUIP_DATE) = ThaiDate(cls.GetValue(CONST_COL_UPD_EQUIP_DATE))
      pData(CONST_COL_UPD_EQUIP_STATUS_DESC) = cls.GetValue(CONST_COL_UPD_EQUIP_STATUS_DESC)
      mCArray.Add pData
   Next i
   mCGridEx.Rebind
   cmdChoose.enabled = True
LoadData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "loadData")
   Err.Raise gErrhandler.LastErrNo, "loadData", gErrhandler.LastErrMsg
End Function
Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบประมาณ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ครั้งที่", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่จัดทำ", 1, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เริ่มตรวจสอบวันที่", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เสร็จวันที่", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ปรับสภาพ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ข้อมูลปรับสภาพ", 1, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "CONST_COL_AUDIT_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "CONST_COL_UPD_EQUIP_STATUS", 0, jgexAlignLeft, , , False)
   m_TotalWidth = 3
   Call modUtil.CrateGrid(grdData, m_GXColumns, m_TotalWidth, 350)
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   grdData.Columns(CONST_COL_SEQ + 1).Width = 750
   grdData.Columns(CONST_COL_BUDGET_YEAR + 1).Width = 1005
   grdData.Columns(CONST_COL_AUDIT_NO + 1).Width = 750
   grdData.Columns(CONST_COL_DOC_NO + 1).Width = 3120
   grdData.Columns(CONST_COL_DOC_DATE + 1).Width = 1560
   grdData.Columns(CONST_COL_AUDIT_DATE_FROM + 1).Width = 1560
   grdData.Columns(CONST_COL_AUDIT_DATE_TO + 1).Width = 1560
   grdData.Columns(CONST_COL_UPD_EQUIP_DATE + 1).Width = 1560
   grdData.Columns(CONST_COL_UPD_EQUIP_STATUS_DESC + 1).Width = 3345

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   grdData.AllowEdit = False

   cmdChoose.enabled = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub



Private Sub grdData_DblClick()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   mDocNo = grdData.value(CONST_COL_DOC_NO + 1)
   mCencel = False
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

Private Sub txtYear_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If mCArray.ItemCount <= 0 Then GoTo BEFORE_EXIT
   mCArray.Clear
   mCGridEx.Rebind
   cmdChoose.enabled = False
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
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

Private Sub txtYear_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii = 13 Then
      If Len(txtYear.Text) <> 4 Then
 
         Call GetResMsg(0, GetMsg(Invalid_Data, "ปีงบประมาณ ", "กรุณาระบุใหม่ "), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtYear.enabled Then txtYear.SetFocus
         GoTo BEFORE_EXIT
      End If
      If Not LoadData Then
         cmdChoose.enabled = False
         GoTo BEFORE_EXIT
      End If
   End If
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
