VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS751 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาเอกสาร พ.20"
   ClientHeight    =   6210
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   7530
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6210
   ScaleWidth      =   7530
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   6210
      TabIndex        =   17
      Top             =   5730
      Width           =   1230
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   60
      TabIndex        =   16
      Top             =   5730
      Width           =   1230
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      ForeColor       =   &H00000000&
      Height          =   1455
      Left            =   90
      TabIndex        =   0
      Top             =   0
      Width           =   7365
      Begin VB.OptionButton optPAY_STATUS 
         BackColor       =   &H00FFFFFF&
         Caption         =   "รอจ่าย"
         Height          =   345
         Index           =   0
         Left            =   1905
         TabIndex        =   10
         Top             =   1020
         Width           =   825
      End
      Begin VB.OptionButton optPAY_STATUS 
         BackColor       =   &H00FFFFFF&
         Caption         =   "จ่ายครบแล้ว"
         Height          =   345
         Index           =   1
         Left            =   2775
         TabIndex        =   11
         Top             =   1020
         Width           =   1245
      End
      Begin VB.OptionButton optPAY_STATUS 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ทั้งหมด"
         Height          =   345
         Index           =   2
         Left            =   4065
         TabIndex        =   12
         Top             =   1020
         Width           =   1065
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   360
         Left            =   5805
         TabIndex        =   13
         Top             =   210
         Width           =   1335
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   345
         Left            =   5805
         TabIndex        =   14
         Top             =   645
         Width           =   1335
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   0
         Left            =   3150
         Style           =   1  'Graphical
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   645
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   330
         Index           =   1
         Left            =   5010
         Style           =   1  'Graphical
         TabIndex        =   8
         TabStop         =   0   'False
         Top             =   645
         Width           =   375
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   0
         Left            =   1920
         TabIndex        =   4
         Top             =   645
         Width           =   1185
         _ExtentX        =   2090
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtF020_NO 
         Height          =   315
         Left            =   1920
         TabIndex        =   2
         Top             =   240
         Width           =   1605
         _ExtentX        =   2831
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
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
         Height          =   315
         Index           =   1
         Left            =   3825
         TabIndex        =   7
         Top             =   660
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "สถานะ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1320
         TabIndex        =   9
         Top             =   1050
         Width           =   465
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "พ.20 เลขที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   870
         TabIndex        =   1
         Top             =   285
         Width           =   960
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่จัดทำ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   780
         TabIndex        =   3
         Top             =   690
         Width           =   1050
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3585
         TabIndex        =   6
         Top             =   690
         Width           =   180
      End
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4140
      Left            =   90
      TabIndex        =   15
      Top             =   1515
      Width           =   7335
      _ExtentX        =   12938
      _ExtentY        =   7303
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
      FormatStyle(1)  =   "frmEMSS751.frx":0000
      FormatStyle(2)  =   "frmEMSS751.frx":015C
      FormatStyle(3)  =   "frmEMSS751.frx":020C
      FormatStyle(4)  =   "frmEMSS751.frx":02C0
      FormatStyle(5)  =   "frmEMSS751.frx":0398
      FormatStyle(6)  =   "frmEMSS751.frx":0450
      ImageCount      =   0
      PrinterProperties=   "frmEMSS751.frx":0530
   End
End
Attribute VB_Name = "frmEMSS751"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS751"
Private Const FORM_TITLE = "ค้นหาเอกสาร พ. 20"
Private Const SCREEN_ID = "EMSS751"

Private Const CONST_F020_ID = 0
Private Const CONST_FROM_ORG_ID = 1
Private Const CONST_FROM_ORG_CODE = 2
Private Const CONST_FROM_ORG_NAME = 3
Private Const CONST_F020_NO = 4
Private Const CONST_F020_DATE = 5
Private Const CONST_F020_DATE_DISPLAY = 6
Private Const CONST_FLAG_REC = 7
Private Const CONST_FLAG_REC_DESC = 8
Private Const CONST_REQ_STATUS = 9
Private Const CONST_REQ_STATUS_DESC = 10
Private Const CONST_COL_COUNT = 11

Private Const CONST_PAY_STATUS_W As String = "W"   'รอจ่าย
Private Const CONST_PAY_STATUS_C As String = "C"   'จ่ายครบแล้ว
Private Const CONST_PAY_STATUS_A As String = "A"   'ทั้งหมด

Private mCArray As CgrdArray
Private mCGridEx As CGridEX

'Selected
Private mSelected As Boolean
Private mF020_ID As String
Private mF020_NO As String
Private mF020_DATE As String

Public Property Get IsSelected() As Boolean
   IsSelected = mSelected
End Property

Public Property Get F020_ID() As String
   F020_ID = mF020_ID
End Property

Public Property Get F020_NO() As String
   F020_NO = mF020_NO
End Property

Public Property Get F020_DATE() As String
   F020_DATE = mF020_DATE
End Property



Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Me.Caption = FORM_TITLE & " [" & SCREEN_ID & "]"
   Call InitForm_Style(Me, True, True)
   Call InitGrid
   Screen.MousePointer = vbDefault
   
   txtF020_NO.MaxLength = 20
   With cmdDate
      .Item(0).Picture = LoadResPicture("CALENDAR", 0)
      .Item(1).Picture = LoadResPicture("CALENDAR", 0)
   End With

   Call DoClear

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

Private Sub Form_Unload(Cancel As Integer)
   Set frmEMSS751 = Nothing
End Sub

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_GXColumns() As GXColumn
Dim m_ColCount As Long
Dim m_TotalWidth As Long

   Call Grid_Init_Default(grdData, True, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "F020_ID", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "FROM_ORG_ID", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสหน่วยงาน", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อหน่วยงาน", 10, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ พ.20", 10, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "F020_DATE", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่", 8, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "FLAG_REC", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 8, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "REQ_STATUS", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะจัดซื้อจัดจ้าง", 10, jgexAlignCenter)
   m_TotalWidth = 55
   
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)

   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   Call mCArray.Init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
  
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
    Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub DoClear()
   txtF020_NO.Text = ""
   mskDate(0).Text = gConstMskDate
   mskDate(1).Text = gConstMskDate
   optPAY_STATUS(0).value = True
   
   mCArray.Clear
   mCGridEx.DataClear
   mCGridEx.Rebind
   cmdChoose.enabled = False
End Sub

Private Function DoSearch() As Boolean
On Error GoTo ErrHandle

Dim pF020_NO As String
Dim pS_DOC_DATE As String
Dim pE_DOC_DATE As String
Dim pPAY_STATUS As String

   pF020_NO = Trim$(txtF020_NO.Text)
   
   If mskDate(0).Text <> gConstMskDate Then
      If Not Validate_Date(mskDate(0).Text, True, , Label3.Caption, , False) Then
         mLock.UnlockUI
         mskDate(0).SetFocus
         GoTo BEFORE_EXIT
      End If
      pS_DOC_DATE = DateDMY2YMD(mskDate(0))
   End If
   
   If mskDate(1).Text <> gConstMskDate Then
      If Not Validate_Date(mskDate(1).Text, True, , Label4.Caption, , False) Then
         mLock.UnlockUI
         mskDate(0).SetFocus
         GoTo BEFORE_EXIT
      End If
      pE_DOC_DATE = DateDMY2YMD(mskDate(1))
      
      If mskDate(0).Text = gConstMskDate Then
         Call MsgBox(GetMsg(Missing_Data, Label3.Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         mskDate(0).SetFocus
         GoTo BEFORE_EXIT
      End If
      
      If DateCompare(Trim$(mskDate(0).Text), Trim$(mskDate(1).Text)) < 0 Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "รูปแบบข้อมูลวันที่เริ่มทำน้อยกว่าวันที่สิ้นสุดการทำ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         mskDate(1).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If pF020_NO = "" And pS_DOC_DATE = "" And pE_DOC_DATE = "" Then
      Call MsgBox(GetMsg(Missing_Data, "เพิ่มในการค้นหา"), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtF020_NO.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If optPAY_STATUS(0).value Then
      pPAY_STATUS = CONST_PAY_STATUS_W
   ElseIf optPAY_STATUS(1).value Then
      pPAY_STATUS = CONST_PAY_STATUS_C
   ElseIf optPAY_STATUS(2).value Then
      pPAY_STATUS = CONST_PAY_STATUS_A
   End If
   
   mCArray.Clear
   mCGridEx.Rebind
   
Dim pSASD_IN As Long
Dim pSASD_OUT As Long
Dim pRET_CODE As String
Dim blnFlagOverLimitRows As Boolean
Dim lngRowCount As Long
Dim lngColCount As Long
Dim pDataReturn() As String
Dim pData() As String
Dim i As Long
   
   pSASD_IN = gSASc.SASDAlloc
   If pF020_NO <> "" Then
      If Not SASDAddVar(gSASc, pSASD_IN, "F020_NO", pF020_NO) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD_IN, "S_DOC_DATE", pS_DOC_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_IN, "E_DOC_DATE", pE_DOC_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_IN, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_IN, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD_IN, "PAY_STATUS", pPAY_STATUS) Then GoTo BEFORE_EXIT
   If Not CallService(gSASc, "E7_LstF020ForPay", pSASD_IN, pSASD_OUT, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Get(gSASc, pSASD_OUT) Then
      GoTo BEFORE_EXIT
   End If
   
   lngRowCount = val(SASDGetValue(gSASc, pSASD_OUT, ROW_COUNT))
   lngColCount = val(SASDGetValue(gSASc, pSASD_OUT, COL_COUNT))
   ReDim pDataReturn(lngColCount - 1)
   ReDim pData(CONST_COL_COUNT - 1)
   
   For i = 0 To lngRowCount - 1
      Call GetData_Record_Array(gSASc, pSASD_OUT, pDataReturn, i)
      pData(CONST_F020_ID) = pDataReturn(0)
      pData(CONST_FROM_ORG_ID) = pDataReturn(3)
      pData(CONST_FROM_ORG_CODE) = pDataReturn(4)
      pData(CONST_FROM_ORG_NAME) = pDataReturn(6)
      pData(CONST_F020_NO) = pDataReturn(1)
      pData(CONST_F020_DATE) = pDataReturn(2)
      pData(CONST_F020_DATE_DISPLAY) = UserDateToThai(pDataReturn(2))
      pData(CONST_FLAG_REC) = pDataReturn(7)
      pData(CONST_FLAG_REC_DESC) = GetFlagRecDesc(pDataReturn(7))
      pData(CONST_REQ_STATUS) = pDataReturn(8)
      pData(CONST_REQ_STATUS_DESC) = pDataReturn(9)
      
      mCArray.Add pData
   Next
   
   mCGridEx.Rebind
   If grdData.ItemCount > 0 Then
      grdData.row = 1
      cmdChoose.enabled = True
   End If
   
   DoSearch = True
   
BEFORE_EXIT:
   On Error Resume Next
   If pSASD_IN <> 0 Then Call gSASc.SASDFree(pSASD_IN)
   If pSASD_OUT <> 0 Then Call gSASc.SASDFree(pSASD_OUT)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoSearch")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
   Resume BEFORE_EXIT
End Function

Private Function GetFlagRecDesc(ByVal pFLAG_REC As String) As String
   Select Case pFLAG_REC
      Case "N":  GetFlagRecDesc = "รอจ่าย"
      Case "P":  GetFlagRecDesc = "ได้รับอะไหล่บางส่วน"
      Case "C":  GetFlagRecDesc = "ได้รับอะไหล่ครบแล้ว"
   End Select
End Function





Private Sub grdData_DblClick()
   Call cmdChoose_Click
End Sub

Private Sub grdData_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      KeyCode = 0
      Call cmdChoose_Click
   End If
End Sub

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate(Index))
   If mskDate(Index).Text <> gConstMskDate Then
       If Not mLock Is Nothing Then mLock.UnlockUI
       mskDate(Index).SetFocus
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

Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call DoClear
   mLock.UnlockUI
   txtF020_NO.SetFocus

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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If DoSearch Then
      mLock.UnlockUI
      grdData.SetFocus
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

Private Sub cmdChoose_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim k As Integer
   k = grdData.row
   If k >= 0 Then
      mSelected = True
      mF020_ID = mCArray.Data(grdData.RowIndex(k), CONST_F020_ID)
      mF020_NO = mCArray.Data(grdData.RowIndex(k), CONST_F020_NO)
      mF020_DATE = mCArray.Data(grdData.RowIndex(k), CONST_F020_DATE)
      Me.Hide
   End If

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

Private Sub cmdClose_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   mSelected = False
   Me.Hide

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdClose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
