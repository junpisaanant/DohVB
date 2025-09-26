VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS294_2 
   BackColor       =   &H80000014&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   6945
   ClientLeft      =   105
   ClientTop       =   675
   ClientWidth     =   10140
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6945
   ScaleWidth      =   10140
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdEnd 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   8835
      TabIndex        =   9
      Top             =   6495
      Width           =   1230
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   15
      TabIndex        =   8
      Top             =   6495
      Width           =   1230
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1185
      Left            =   30
      TabIndex        =   10
      Top             =   30
      Width           =   10035
      Begin VB.CommandButton cmdOrg 
         Caption         =   "..."
         Height          =   300
         Left            =   2280
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   720
         Width           =   360
      End
      Begin VB.ComboBox cboStatus 
         Height          =   315
         Left            =   6210
         Style           =   2  'Dropdown List
         TabIndex        =   2
         Top             =   270
         Width           =   1695
      End
      Begin VB.ComboBox cboMonth 
         Height          =   315
         Left            =   3180
         Style           =   2  'Dropdown List
         TabIndex        =   1
         Top             =   270
         Width           =   1695
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   8580
         TabIndex        =   5
         Top             =   270
         Width           =   1335
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   8580
         TabIndex        =   6
         Top             =   630
         Width           =   1335
      End
      Begin EMS.SmartTextBox txtBudgetYear 
         Height          =   315
         Left            =   1575
         TabIndex        =   0
         Top             =   270
         Width           =   705
         _ExtentX        =   1244
         _ExtentY        =   556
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
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Left            =   2700
         TabIndex        =   14
         TabStop         =   0   'False
         Top             =   720
         Width           =   3315
         _ExtentX        =   5847
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         Locked          =   -1  'True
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
         Height          =   300
         Left            =   1575
         TabIndex        =   3
         Top             =   720
         Width           =   675
         _ExtentX        =   1191
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin VB.Label lblOrgCode 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000014&
         Caption         =   "ศูนย์เครื่องจักรกล"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   240
         TabIndex        =   15
         Top             =   773
         Width           =   1260
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "สถานะข้อมูล"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   1
         Left            =   5310
         TabIndex        =   13
         Top             =   330
         Width           =   840
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ปี พ.ศ."
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   990
         TabIndex        =   12
         Top             =   330
         Width           =   480
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "เดือน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   0
         Left            =   2700
         TabIndex        =   11
         Top             =   330
         Width           =   390
      End
   End
   Begin GridEX20.GridEX GridRent1 
      Height          =   5205
      Left            =   30
      TabIndex        =   7
      Top             =   1230
      Width           =   10035
      _ExtentX        =   17701
      _ExtentY        =   9181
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
      FormatStyle(1)  =   "frmEMSS294_2.frx":0000
      FormatStyle(2)  =   "frmEMSS294_2.frx":015C
      FormatStyle(3)  =   "frmEMSS294_2.frx":020C
      FormatStyle(4)  =   "frmEMSS294_2.frx":02C0
      FormatStyle(5)  =   "frmEMSS294_2.frx":0398
      FormatStyle(6)  =   "frmEMSS294_2.frx":0450
      ImageCount      =   0
      PrinterProperties=   "frmEMSS294_2.frx":0530
   End
End
Attribute VB_Name = "frmEMSS294_2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS294_2"
Private Const SCREEN_ID = "EMSS294_2"
Private Const TITLE_NAME = "ค้นหาข้อมูลการตรวจสอบเครื่องจักรกลที่ไม่มีสัญญาเช่าประจำวัน"
Private mGridEX As CGridEX
Private mArray As CgrdArray
Private BUDGET_EQUIP_TYPE As String




Private Const STATUS_Y = "Y"
Private Const STATUS_Y_DESC = "ปรับปรุงข้อมูล"
Private Const STATUS_N = "N"
Private Const STATUS_N_DESC = "ยังไม่ปรับปรุงข้อมูล"

Private Const CONST_SEQ = 0
Private Const CONST_DOC_DATE = 1
Private Const CONST_REPORTER_NAME = 2
Private Const CONST_REPORTER_POS = 3
Private Const CONST_REPORTER_DATETIME = 4
Private Const CONST_STATUS = 5
Private Const CONST_REPORT_NO_RENT_ID = 6
Private Const CONST_COL_COUNT = 7

Private m_Cancel As Boolean
Private mREPORT_NO_RENT_ID As String
Private mDocDate As String
Private mOrgId As String
Private mOrgCode As String
Private mOrgName As String


Public Property Get SelectCancel() As Boolean
   SelectCancel = m_Cancel
End Property
Public Property Get REPORT_NO_RENT_ID() As String
   REPORT_NO_RENT_ID = mREPORT_NO_RENT_ID
End Property

Public Property Get DOC_DATE() As String
   DOC_DATE = mDocDate
End Property

Public Property Get ORG_ID() As String
   ORG_ID = mOrgId
End Property

Public Property Get ORG_CODE() As String
  ORG_CODE = mOrgCode
End Property

Public Property Get ORG_NAME() As String
   ORG_NAME = mOrgName
End Property

Private Sub cboMonth_Change()
On Error GoTo ErrHandle
Call ClearGrid
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboMonth_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ClearGrid()
On Error GoTo ErrHandle
   
   If mArray.ItemCount <= 0 Then GoTo BEFORE_EXIT
   
   mArray.Clear
   mGridEX.Rebind
 
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Function

Private Sub cboStatus_Change()
On Error GoTo ErrHandle
Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboStatus_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearField
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdChoose_Click()
On Error GoTo ErrHandle

   If Not MyChooseClick Then GoTo BEFORE_EXIT

   
BEFORE_EXIT:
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

   m_Cancel = True
   Me.Hide
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEnd_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdEnd_Click", gErrhandler.LastErrMsg
End Sub
Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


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

Private Sub cmdOrg_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call LoadDataOrgList(mskOrgCode, txtOrgName)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_Click")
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
   If Not LoadData Then mArray.Clear: mGridEX.Rebind: mLock.UnlockUI: txtBudgetYear.SetFocus: GoTo BEFORE_EXIT
   cmdChoose.Enabled = True
   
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


Private Sub SetSelectApprorg()
On Error GoTo ErrHandle

  
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetSelectApprorg")
   Err.Raise gErrhandler.LastErrNo, "SetSelectApprorg", gErrhandler.LastErrMsg
End Sub

Private Sub Command1_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm As frmEMSS138
   Set frm = New frmEMSS138
   frm.show vbModal


   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Command1_Click")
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
   Call InitGrid
   m_Cancel = True
   cmdChoose.Enabled = False
   
   Call LoadComboMonth(cboMonth)
   
   cboStatus.AddItem ""
   cboStatus.AddItem STATUS_Y_DESC
   cboStatus.AddItem STATUS_N_DESC
   
   txtBudgetYear.Text = val(Mid(gCurrentDateTime, 1, 4)) + 543
   cboMonth.listindex = val(Mid(gCurrentDateTime, 6, 2)) - 1
   
   Call InitOrgHeader
   If Not gUser.IsOrgCenter Then
      mskOrgCode.Enabled = False
      cmdOrg.Enabled = False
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

Private Sub InitOrgHeader()
On Error GoTo ErrHandle

mskOrgCode.tag = gUser.ORG_ID
mskOrgCode.Text = Format_Org(gUser.ORG_FULLCODE)
txtOrgName.Text = gUser.ORG_NAME

BEFORE_EXIT:
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitOrgHeader")
   Err.Raise gErrhandler.LastErrNo, "InitOrgHeader", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
            
   txtBudgetYear.Text = ""
   cboMonth.listindex = -1
   cboStatus.listindex = -1
   
   Call InitOrgHeader
   
   mArray.Clear
   mGridEX.Rebind
   cmdChoose.Enabled = False
   
   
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
   Set frmEMSS296 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Sub GridRent1_DblClick()
On Error GoTo ErrHandle

   If Not MyChooseClick Then GoTo BEFORE_EXIT

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridRent1_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub GridRent1_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle

   If KeyCode = 13 Then
      If Not MyChooseClick Then GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridRent1_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub lblorgname_Click()

End Sub

Private Sub mskDate_GotFocus(Index As Integer)
On Error GoTo ErrHandle

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "mskDate_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtDoc_no_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   mArray.Clear
   mGridEX.Rebind
   cmdChoose.Enabled = False
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtDoc_no_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Call Grid_Init_Default(GridRent1, False, True, True)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้รายงาน", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ตำแหน่งผู้รายงาน", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันเวลาที่รายงาน", 3, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 3, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ID", 3, jgexAlignLeft, , , False)

m_TotalWidth = 14



Call CrateGrid(GridRent1, m_GXColumns, m_TotalWidth)

Call mArray.init(CONST_COL_COUNT)
Call mGridEX.InitObject(GridRent1, mArray, , False)

 GridRent1.Columns(1).Width = 615
 GridRent1.Columns(2).Width = 1245
 GridRent1.Columns(3).Width = 2085
 GridRent1.Columns(4).Width = 2190
 GridRent1.Columns(5).Width = 1815
 GridRent1.Columns(6).Width = 1740
 GridRent1.Columns(7).Width = 1995


mGridEX.AutoSortColumn = False
mGridEX.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long: Dim rcode As Long
Dim RowCount As Long: Dim sData As String
Dim pData() As String
Dim BUDGETYEAR As String
Dim cls As clsPipeData
Dim strTemp As String
Dim updStatus As String
Dim strOrgId As String
Dim i As Long
   mArray.Clear
   mGridEX.Rebind


   LoadData = False
   Call GetIndexOfCboMonth(cboMonth, strTemp)
   
   Select Case cboStatus.Text
      Case STATUS_N_DESC: updStatus = STATUS_N
      Case STATUS_Y_DESC: updStatus = STATUS_Y
      Case "": updStatus = ""
   End Select
   
   strOrgId = mskOrgCode.tag
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   'input Data


   If Not SASDAddVar(gSASc, pSASD, "SRH_YEAR", Trim$(txtBudgetYear.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "SRH_MONTH", strTemp) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", strOrgId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "UPD_STATUS", updStatus) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   
   
   If Not CallService(gSASc, "E2_LstReportNoRent2", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION + 100, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT

   sData = SASDGetValue(gSASc, rcode, "ROW_COUNT")

   

   RowCount = val(sData)
   
   ReDim pData(CONST_COL_COUNT - 1) As String
   
   Set cls = New clsPipeData
   If Not cls.init(gSASc, ColumnPipe, RowCount, CONST_COL_COUNT, rcode) Then GoTo BEFORE_EXIT



   Call cls.SetValue(CONST_REPORT_NO_RENT_ID, "REPORT_NO_RENT_ID")
   Call cls.SetValue(CONST_DOC_DATE, "DOC_DATE")
   Call cls.SetValue(CONST_REPORTER_NAME, "REPORTER_NAME")
   Call cls.SetValue(CONST_REPORTER_POS, "REPORTER_POS")
   Call cls.SetValue(CONST_REPORTER_DATETIME, "REPORTER_DATE")
   Call cls.SetValue(CONST_STATUS, "UPD_STATUS_DESC")

   For i = 1 To RowCount
      pData(CONST_SEQ) = i
      pData(CONST_REPORT_NO_RENT_ID) = cls.GetValue(CONST_REPORT_NO_RENT_ID)
      pData(CONST_DOC_DATE) = ThaiDate(cls.GetValue(CONST_DOC_DATE))
      pData(CONST_REPORTER_NAME) = cls.GetValue(CONST_REPORTER_NAME)
      pData(CONST_REPORTER_POS) = cls.GetValue(CONST_REPORTER_POS)
      pData(CONST_REPORTER_DATETIME) = UserDateToThai(cls.GetValue(CONST_REPORTER_DATETIME))
      pData(CONST_STATUS) = cls.GetValue(CONST_STATUS)
      mArray.Add pData
   Next i
   
   mGridEX.Rebind
   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim sFormat As String

   ValidateData = False

   If Trim$(txtBudgetYear.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ปี พ.ศ."), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtBudgetYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboMonth.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "เดือน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      cboMonth.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(mskOrgCode.Text) = gConstOrgFormat Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblOrgCode.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If mskOrgCode.Enabled Then mskOrgCode.SetFocus
      GoTo BEFORE_EXIT
   Else
      If Not GetOrg_ID(mskOrgCode, lblOrgCode.Caption, txtOrgName) Then
         If mskOrgCode.Enabled Then mskOrgCode.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   ValidateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function MyChooseClick() As Boolean
On Error GoTo ErrHandle

   MyChooseClick = False
   
   If mArray.ItemCount <> 0 Then
      mDocDate = mArray(GridRent1.row, CONST_DOC_DATE)
      mOrgId = mskOrgCode.tag
      mOrgCode = mskOrgCode.Text
      mOrgName = txtOrgName.Text
      m_Cancel = False
      Me.Hide
   End If

   MyChooseClick = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyChooseClick")
   Err.Raise gErrhandler.LastErrNo, "MyChooseClick", gErrhandler.LastErrMsg
End Function

Private Sub mskOrgCode_Change()
On Error GoTo ErrHandle

   txtOrgName.Text = ""
   
   Call ClearGrid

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

Private Sub mskOrgCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   Dim pOrgID As String
   Dim pOrgCode As String
   Dim pOrgSubCode As String
   Dim pOrgName As String

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If mskOrgCode.Text = gConstOrgFormat Then GoTo BEFORE_EXIT
   If KeyCode = 13 Then
      If Not Validate_Org(mskOrgCode, , "หน่วยงานต้นสังกัด") Then mLock.UnlockUI: If mskOrgCode.Enabled Then mskOrgCode.SetFocus: GoTo BEFORE_EXIT

      If Not modLookup.GetOrg(pOrgCode, pOrgSubCode, pOrgID, pOrgName, mskOrgCode) Then GoTo BEFORE_EXIT
    
      mskOrgCode.tag = pOrgID
      mskOrgCode.Text = pOrgCode & "-" & pOrgSubCode
      txtOrgName.Text = pOrgName
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBudgetYear_Change()
On Error GoTo ErrHandle
Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBudgetYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtBudgetYear_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtBudgetYear)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBudgetYear_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub LoadDataOrgList(ByRef txt As control, ByRef txtName As control)
On Error GoTo ErrHandle
   Dim frm As frmEMSS138
   Dim sData As String

   Set frm = New frmEMSS138
   frm.gService_Type = gOrgLevel.Department
   frm.gAmphur_Level = "Y"
   Load frm
   frm.show vbModal
   
   If Not frm.SelectCancel Then
      mskOrgCode.tag = frm.gORG_ID
      mskOrgCode.Text = frm.gORG_CODE & "-" & frm.gORG_SUBCODE
      txtOrgName.Text = frm.gORG_NAME
   End If
   
   mLock.UnlockUI
   
   mskOrgCode.SetFocus
   
   Unload frm
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataOrgList")
   Err.Raise gErrhandler.LastErrNo, "LoadDataOrgList", gErrhandler.LastErrMsg
End Sub

Private Function GetOrg_ID(mskAd As MaskEdBox, ByVal pCaption As String, DescAdderss As SmartTextBox) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pData(10) As String
Dim mServiceName As String
Dim sOrg_code As String, sOrgSubCode As String
GetOrg_ID = False

Call SplitOrg_Code(mskAd.Text, sOrg_code, sOrgSubCode)
pSASD = gSASc.SASDAlloc
If Not modUtil.SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSASc, pSASD, "ORG_INT_TYPE", "I") Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSASc, pSASD, "ORG_CODE", sOrg_code) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSASc, pSASD, "ORG_SUBCODE", sOrgSubCode) Then GoTo BEFORE_EXIT


mServiceName = "E1_GetOrg"
If Not modUtil.CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
sData = gSASc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
   Call GetResMsg(0, GetMsg(No_Data_Found, pCaption), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

pData(0) = SASDGetValue(gSASc, rcode, "ORG_ID")
pData(1) = SASDGetValue(gSASc, rcode, "ORG_NAME")
pData(2) = SASDGetValue(gSASc, rcode, "ORG_CENTER")
pData(3) = SASDGetValue(gSASc, rcode, "ORG_TASK")
pData(4) = SASDGetValue(gSASc, rcode, "ORG_LEVEL")
pData(5) = SASDGetValue(gSASc, rcode, "PRV_ID")
pData(6) = ""
pData(7) = ""
pData(8) = SASDGetValue(gSASc, rcode, "ORG_PORTION")
pData(9) = SASDGetValue(gSASc, rcode, "STATUS")
pData(10) = SASDGetValue(gSASc, rcode, "ORG_ID_PARENT")

mskAd.Text = sOrg_code & "-" & sOrgSubCode
mskAd.tag = Trim$(pData(0))
DescAdderss.Text = pData(1)

GetOrg_ID = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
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
