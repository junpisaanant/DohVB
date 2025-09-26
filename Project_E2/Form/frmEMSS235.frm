VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS235 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   6420
   ClientLeft      =   105
   ClientTop       =   675
   ClientWidth     =   10485
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6420
   ScaleWidth      =   10485
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1155
      Left            =   45
      TabIndex        =   11
      Top             =   45
      Width           =   10335
      Begin VB.ComboBox cboAppr 
         Height          =   315
         Left            =   6345
         Style           =   2  'Dropdown List
         TabIndex        =   3
         Top             =   675
         Width           =   1650
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   8520
         TabIndex        =   5
         Top             =   660
         Width           =   1335
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   8520
         TabIndex        =   4
         Top             =   300
         Width           =   1335
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   2760
         Style           =   1  'Graphical
         TabIndex        =   9
         TabStop         =   0   'False
         Top             =   675
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   1
         Left            =   5040
         Style           =   1  'Graphical
         TabIndex        =   10
         TabStop         =   0   'False
         Top             =   660
         Width           =   375
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   0
         Left            =   1350
         TabIndex        =   1
         Top             =   675
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtDoc_no 
         Height          =   315
         Left            =   1350
         TabIndex        =   0
         Top             =   270
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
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
         Left            =   3600
         TabIndex        =   2
         Top             =   660
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label lblAappname 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "สถานะ"
         ForeColor       =   &H00000000&
         Height          =   270
         Left            =   5610
         TabIndex        =   15
         Top             =   690
         Width           =   615
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่ขอเลิกเช่า"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   195
         TabIndex        =   14
         Top             =   330
         Width           =   1065
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่จัดทำ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   570
         TabIndex        =   13
         Top             =   690
         Width           =   690
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3300
         TabIndex        =   12
         Top             =   720
         Width           =   180
      End
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   45
      TabIndex        =   7
      Top             =   6000
      Width           =   1230
   End
   Begin VB.CommandButton cmdEnd 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   9150
      TabIndex        =   8
      Top             =   6000
      Width           =   1230
   End
   Begin GridEX20.GridEX GridRent1 
      Height          =   4755
      Left            =   45
      TabIndex        =   6
      Top             =   1200
      Width           =   10335
      _ExtentX        =   18230
      _ExtentY        =   8387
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
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmEMSS235.frx":0000
      FormatStyle(2)  =   "frmEMSS235.frx":015C
      FormatStyle(3)  =   "frmEMSS235.frx":020C
      FormatStyle(4)  =   "frmEMSS235.frx":02C0
      FormatStyle(5)  =   "frmEMSS235.frx":0398
      FormatStyle(6)  =   "frmEMSS235.frx":0450
      FormatStyle(7)  =   "frmEMSS235.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmEMSS235.frx":0550
   End
End
Attribute VB_Name = "frmEMSS235"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS235"
Private Const SCREEN_ID = "EMSS235"
Private Const TITLE_NAME = "ค้นหาเลขที่ขอเลิกเช่าเครื่องจักร"

Private mGridEX As CGridEX
Private mArray As CgrdArray
Private BUDGET_EQUIP_TYPE As String




Private Const CONST_DOC_NO = 0 'เลขที่ขอเลิกเช่า
Private Const CONST_DOC_DATE = 1 'วันที่จัดทำ
Private Const CONST_RENT_ORG_ID = 2
Private Const CONST_RENT_ORG_CODE = 3 'หน่วยงานผู้ให้เช่า
Private Const CONST_RENT_ORG_NAME = 4 'ชื่อหน่วยงานผู้ให้เช่า
Private Const CONST_FLAG_APPR = 5
Private Const CONST_FLAG_APPR_DESC = 6
Private Const CONST_RENT_DOC_NO = 7
Private Const CONST_CANCEL_RENT_ID = 8
Private Const CONST_COL_COUNT = 9

Private m_Cancel As Boolean
Private mDoc_no As String
Private mDocDate As String
Private Const F_APPR_OPEN = "O"
Private Const F_APPR_YES = "Y"
Private Const F_APPR_NO = "N"
Private Const F_APPR_ALL = ""
Private Const N_APPR_ALL = ""
Private Const N_APPR_OPEN = "จัดทำ"
Private Const N_APPR_YES = "ให้เลิกเช่า"
Private Const N_APPR_NO = "ไม่ให้เลิกเช่า"

Private mCboAppr() As String


Public Property Get SelectCancel() As Boolean
   SelectCancel = m_Cancel
End Property
Public Property Get gDOC_NO() As String
   gDOC_NO = mDoc_no
End Property

Public Property Get gDOC_DATE() As String
   gDOC_DATE = mDocDate
End Property




Private Sub cboAppr_Change()
On Error GoTo ErrHandle

   mArray.Clear
   mGridEX.Rebind
   cmdChoose.enabled = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboAppr_Change")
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
   Unload Me
   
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

   Unload Me
   m_Cancel = True
   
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
   If Not LoadData Then mArray.Clear: mGridEX.DataClear: mLock.UnlockUI: txtDoc_no.SetFocus: GoTo BEFORE_EXIT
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

Private Sub SetSelectAppr()
On Error GoTo ErrHandle


   cboAppr.Clear
   With cboAppr
      .AddItem N_APPR_ALL
      .AddItem N_APPR_OPEN
      .AddItem N_APPR_YES
      .AddItem N_APPR_NO
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetSelectAppr")
   Err.Raise gErrhandler.LastErrNo, "SetSelectAppr", gErrhandler.LastErrMsg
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
   m_Cancel = True
   cmdChoose.enabled = False
   BUDGET_EQUIP_TYPE = gSelectBudget
   With cmdDate
      .Item(0).Picture = LoadResPicture("CALENDAR", 0)
      .Item(1).Picture = LoadResPicture("CALENDAR", 0)
   End With
   
   Call SetSelectAppr
   cboAppr.listindex = 0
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
         If obj.name = mskDate(0).name Or obj.name = mskDate(1).name Then
            obj.Text = gConstMskDate
         End If
      End If
   Next
   
   mArray.Clear
   mGridEX.Rebind
   cmdChoose.enabled = False
   cboAppr.listindex = 0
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
   Set frmEMSS235 = Nothing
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
Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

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
Private Sub mskDate_GotFocus(Index As Integer)
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDate(Index))
   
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
   cmdChoose.enabled = False
   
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
Private Sub txtDoc_no_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtDoc_no)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDoc_no_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtDoc_no_GotFocus", gErrhandler.LastErrMsg
End Sub
Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Call Grid_Init_Default(GridRent1, False, True, True)
        

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ขอเลิกเช่า", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำ", 3, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "RENT_ORG_ID", 0, jgexAlignCenter, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสศูนย์เครื่องจักรกลผู้ให้เช่า", 3, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อศูนย์เครื่องจักรกลผู้ให้เช่า", 5, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 3, jgexAlignLeft, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 3, jgexAlignLeft)
m_TotalWidth = 17
   
Call CrateGrid(GridRent1, m_GXColumns, m_TotalWidth)

Call mArray.init(CONST_COL_COUNT)
Call mGridEX.InitObject(GridRent1, mArray, , False)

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
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim sData2 As String
Dim pData() As String
Dim sDOC_NO As String, sDoc_no_like As String
Dim sDOH_ID As String
Dim sDateFrom As String
Dim sDateTo As String
Dim sFormat As String
Dim pDataReturn() As String
Dim rowCount As Long
Dim Colcount As String
Dim cls As clsPipeData
Dim pTmp1 As String
Dim i As Long

   LoadData = False

   mArray.Clear
   pSASD = gSASc.SASDAlloc

   'input Data

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   If Trim$(txtDoc_no.Text) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "DOC_NO", Trim$(txtDoc_no.Text)) Then GoTo BEFORE_EXIT
   End If
   
      
   Select Case cboAppr.Text
      Case N_APPR_ALL: pTmp1 = F_APPR_ALL
      Case N_APPR_OPEN: pTmp1 = F_APPR_OPEN
      Case N_APPR_YES: pTmp1 = F_APPR_YES
      Case N_APPR_NO: pTmp1 = F_APPR_NO
   End Select
   
   
   If Not SASDAddVar(gSASc, pSASD, "FLAG_APPR", pTmp1) Then GoTo BEFORE_EXIT
 
      
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT

   If mskDate(0).Text <> gConstMskDate Then
      sDateFrom = DateDMY2YMD(Trim$(mskDate(0).Text))
      If Not SASDAddVar(gSASc, pSASD, "DOC_DATE_FROM", sDateFrom) Then GoTo BEFORE_EXIT
   End If
   If mskDate(1).Text <> gConstMskDate Then
      sDateTo = DateDMY2YMD(Trim$(mskDate(1).Text))
      If Not SASDAddVar(gSASc, pSASD, "DOC_DATE_TO", sDateTo) Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   
   ' *** Call Service ***
   If Not CallService(gSASc, "E2_LstCancelRentNum", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION + 100, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
    If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT

   'Output Data
   sData = SASDGetValue(gSASc, rcode, "ROWS")
   sData2 = SASDGetValue(gSASc, rcode, "COLUMNS")
   
   rowCount = val(sData)
   Colcount = val(sData2)

   If rowCount < 1 Then GoTo BEFORE_EXIT
   
   Set cls = New clsPipeData
   If Not cls.init(gSASc, ColumnPipe, rowCount, CONST_COL_COUNT, rcode) Then GoTo BEFORE_EXIT

   ReDim pDataReturn(CONST_COL_COUNT - 1) As String
   ReDim pData(CONST_COL_COUNT - 1) As String

   For i = 0 To rowCount - 1
      Call GetData_Record_Array(gSASc, rcode, pDataReturn, i)
      pData(CONST_DOC_NO) = pDataReturn(CONST_DOC_NO)
      pData(CONST_DOC_DATE) = UserDateToThai(pDataReturn(CONST_DOC_DATE))
      pData(CONST_RENT_ORG_CODE) = Format_Org(pDataReturn(CONST_RENT_ORG_CODE), True)
      pData(CONST_RENT_ORG_NAME) = pDataReturn(CONST_RENT_ORG_NAME)
      pData(CONST_FLAG_APPR) = pDataReturn(CONST_FLAG_APPR)
      pData(CONST_RENT_DOC_NO) = pDataReturn(CONST_RENT_DOC_NO)
      pData(CONST_RENT_ORG_ID) = pDataReturn(CONST_RENT_ORG_ID)
      pData(CONST_CANCEL_RENT_ID) = pDataReturn(CONST_CANCEL_RENT_ID)
      
      Select Case pData(CONST_FLAG_APPR)
         Case F_APPR_ALL: pData(CONST_FLAG_APPR_DESC) = N_APPR_ALL
         Case F_APPR_OPEN: pData(CONST_FLAG_APPR_DESC) = N_APPR_OPEN
         Case F_APPR_YES: pData(CONST_FLAG_APPR_DESC) = N_APPR_YES
         Case F_APPR_NO: pData(CONST_FLAG_APPR_DESC) = N_APPR_NO
      End Select
      
      mArray.Add pData
   Next i

   mGridEX.Rebind
   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function
Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   Dim sFormat As String
   Dim sFlagValidate As Boolean

   ValidateData = False
   sFlagValidate = True
   
   If Trim$(txtDoc_no.Text) <> "" Then
      sFlagValidate = False
   End If

   If Not Validate_Date(mskDate(0).Text, False, , "วันที่จัดทำ", , False) Then
      mLock.UnlockUI
      mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not Validate_Date(mskDate(1).Text, False, , "ถึง", , False) Then
      mLock.UnlockUI
      mskDate(1).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateDateFromTo(mskDate(0).Text, mskDate(1).Text, "วันที่จัดทำ", "ถึง", False) Then
      mLock.UnlockUI
      mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   
   If Trim$(cboAppr.Text) <> "" Then
      sFlagValidate = False
   End If
   
   If sFlagValidate Then
      Call GetResMsg(0, GetMsg(Require_Data_InGrid), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtDoc_no.SetFocus
      GoTo BEFORE_EXIT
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
      mDoc_no = mArray.data(GridRent1.RowIndex(GridRent1.row), CONST_DOC_NO)
      mDocDate = mArray.data(GridRent1.RowIndex(GridRent1.row), CONST_DOC_DATE)
      m_Cancel = False
      Unload Me
   End If

   MyChooseClick = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyChooseClick")
   Err.Raise gErrhandler.LastErrNo, "MyChooseClick", gErrhandler.LastErrMsg
End Function


