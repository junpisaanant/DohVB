VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS862 
   BackColor       =   &H00FFFFFF&
   Caption         =   "ค้นหาเลขที่ พ.1-26"
   ClientHeight    =   5160
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   8340
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   5160
   ScaleWidth      =   8340
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1155
      Left            =   60
      TabIndex        =   11
      Top             =   0
      Width           =   8235
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   6720
         TabIndex        =   6
         Top             =   240
         Width           =   1335
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   6720
         TabIndex        =   7
         Top             =   645
         Width           =   1335
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   3300
         Picture         =   "frmEMSS862.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   630
         Width           =   405
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   1
         Left            =   6150
         Picture         =   "frmEMSS862.frx":0700
         Style           =   1  'Graphical
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   630
         Width           =   405
      End
      Begin EMS.SmartTextBox txtBUDGET_YEAR 
         Height          =   315
         Left            =   1995
         TabIndex        =   0
         Top             =   270
         Width           =   705
         _ExtentX        =   1244
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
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
      Begin EMS.SmartTextBox txtP126_DOC_NO 
         Height          =   315
         Left            =   4830
         TabIndex        =   1
         Top             =   270
         Width           =   1425
         _ExtentX        =   2514
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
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
         Index           =   0
         Left            =   1995
         TabIndex        =   2
         Top             =   630
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   1
         Left            =   4845
         TabIndex        =   4
         Top             =   630
         Width           =   1275
         _ExtentX        =   2249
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
         Caption         =   "ประจำปีงบประมาณ "
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   555
         TabIndex        =   15
         Top             =   315
         Width           =   1350
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่พ.1-26"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3915
         TabIndex        =   14
         Top             =   300
         Width           =   825
      End
      Begin VB.Label lblDate_to 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         Height          =   195
         Left            =   4590
         TabIndex        =   13
         Top             =   630
         Width           =   180
      End
      Begin VB.Label lblDate_from 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ พ.1-26"
         Height          =   195
         Left            =   1035
         TabIndex        =   12
         Top             =   630
         Width           =   825
      End
   End
   Begin VB.CommandButton cmdOk 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   60
      TabIndex        =   9
      Top             =   4740
      Width           =   1230
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   7080
      TabIndex        =   10
      Top             =   4740
      Width           =   1230
   End
   Begin GridEX20.GridEX grdEX 
      Height          =   3465
      Left            =   60
      TabIndex        =   8
      Top             =   1215
      Width           =   8205
      _ExtentX        =   14473
      _ExtentY        =   6112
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
      ColumnsCount    =   2
      Column(1)       =   "frmEMSS862.frx":0E00
      Column(2)       =   "frmEMSS862.frx":0EC8
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS862.frx":0F6C
      FormatStyle(2)  =   "frmEMSS862.frx":10C8
      FormatStyle(3)  =   "frmEMSS862.frx":1178
      FormatStyle(4)  =   "frmEMSS862.frx":122C
      FormatStyle(5)  =   "frmEMSS862.frx":1304
      FormatStyle(6)  =   "frmEMSS862.frx":13BC
      ImageCount      =   0
      PrinterProperties=   "frmEMSS862.frx":149C
   End
End
Attribute VB_Name = "frmEMSS862"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS857"
Private Const TITLE_NAME = "ค้นหาเลขที่ พ.1-26"
Private Const SCREEN_ID = "EMSS862"

Private Const CONST_COL_COUNT = 10
Private Const CONST_BUDGET_YEAR = 0
Private Const CONST_DOC_NO = 1
Private Const CONST_DOC_DATE = 2
Private Const CONST_P126_DOC_NO = 3
Private Const CONST_P126_DOC_DATE = 4
Private Const CONST_DISPLAY_STATUS = 5
Private Const CONST_DISPOSAL_DATE = 6
Private Const CONST_DISPOSAL_ID = 7
Private Const CONST_P126_ID = 8
Private Const CONST_DOC_STATUS = 9

Private mCArray As CgrdArray
Private mCGridEx As CGridEX
Private mDialogResult As VbMsgBoxResult
Private mSelectedIndex As Long

Public Property Get out_SELECTED_INDEX() As Long
   out_SELECTED_INDEX = mSelectedIndex
End Property

Public Property Get out_ROW_COUNT() As Long
   out_ROW_COUNT = mCArray.ItemCount
End Property

Public Property Get out_BUDGET_YEAR(ByVal Index As Long) As String
   out_BUDGET_YEAR = mCArray.data(Index + 1, CONST_BUDGET_YEAR)
End Property

Public Property Get out_DOC_NO(ByVal Index As Long) As String
   out_DOC_NO = mCArray.data(Index + 1, CONST_DOC_NO)
End Property

Public Property Get out_DOC_DATE(ByVal Index As Long) As String
   out_DOC_DATE = mCArray.data(Index + 1, CONST_DOC_DATE)
End Property

Public Property Get out_DOC_STATUS(ByVal Index As Long) As String
   out_DOC_STATUS = mCArray.data(Index + 1, CONST_DOC_STATUS)
End Property

Public Property Get out_P126_DOC_NO(ByVal Index As Long) As String
   out_P126_DOC_NO = mCArray.data(Index + 1, CONST_P126_DOC_NO)
End Property

Public Property Get out_P126_DOC_DATE(ByVal Index As Long) As String
   out_P126_DOC_DATE = mCArray.data(Index + 1, CONST_P126_DOC_DATE)
End Property

Public Property Get out_DISPOSAL_DATE(ByVal Index As Long) As String
   out_DISPOSAL_DATE = mCArray.data(Index + 1, CONST_DISPOSAL_DATE)
End Property

Public Property Get out_DISPOSAL_ID(ByVal Index As Long) As String
   out_DISPOSAL_ID = mCArray.data(Index + 1, CONST_DISPOSAL_ID)
End Property

Public Property Get out_P126_ID(ByVal Index As Long) As String
   out_P126_ID = mCArray.data(Index + 1, CONST_P126_ID)
End Property


Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call ClickCalendar(MskDate(Index))
   If Not mLock Is Nothing Then mLock.UnlockUI
   MskDate(Index).SetFocus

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

Private Sub Form_Initialize()
   mSelectedIndex = -1
   mDialogResult = vbCancel
   Set mLock = New clsLockUI
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   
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

Private Sub Form_Load()
On Error GoTo ErrHandle
   Call mLock.init(Me)
   If Not mLock.lockUI Then
      Exit Sub
   End If

Call InitForm_Style(Me, True, True, True)
Call SET_UI
Call InitGrid
Call ClearField
cmdOk.enabled = False
'txtBUDGET_YEAR.SetFocus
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
On Error GoTo ErrHandle

   If Not mLock Is Nothing Then Set mLock = Nothing
   If Not frmEMSS841 Is Nothing Then Set frmEMSS841 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Sub SET_UI()
On Error GoTo ErrHandle

Call CenterForm(Me)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SET_UI")
   Err.Raise gErrhandler.LastErrNo, "SET_UI", gErrhandler.LastErrMsg
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
mDialogResult = vbCancel
Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdExit_Click", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim aCols() As GXColumn
Dim nCols As Long

   Call Grid_Init_Default(grdEX, False, True, True)
   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "ปีงบประมาณ", 3, jgexAlignCenter)
   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "เลขที่ประกาศ", 4, jgexAlignLeft)
   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "วันที่จัดทำ", 3, jgexAlignCenter)
   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "เลขที่ พ.1-26", 3, jgexAlignLeft)
   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "วันที่ พ.1-26", 4, jgexAlignCenter)
   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "สถานะปรับปรุง", 3, jgexAlignLeft)
   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "วันที่จำหน่าย", 4, jgexAlignCenter)
   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "DISPOSAL_ID", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "P126_ID", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(aCols, nCols, jgexText, jgexEditNone, "DOC_STATUS", 0, jgexAlignLeft, , , False)
   Call CrateGrid(grdEX, aCols, 18)

   Set mCArray = New CgrdArray
   Call mCArray.init(nCols)

   Set mCGridEx = New CGridEX
   Call mCGridEx.InitObject(grdEX, mCArray, , False)
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
            
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
   Next

   MskDate(0).Text = gConstMskDate
   MskDate(1).Text = gConstMskDate

Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call ClearField
   mCArray.Clear
   mCGridEx.DataClear
   mCGridEx.Rebind
   cmdOk.enabled = False
   mLock.UnlockUI
   txtBUDGET_YEAR.SetFocus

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

Public Property Get DialogResult() As VbMsgBoxResult
   DialogResult = mDialogResult
End Property

Private Function LoadData(ByVal sBudgetYear As String, ByVal sP126DocNo As String, ByVal sLikeDocNo As String, ByVal sDateFrom As String, ByVal sDateTo As String) As Boolean
On Error GoTo ErrHandle
Dim pInSASD As Long
Dim pOutSASD As Long
Dim mServiceName As String
Dim s As String
Dim r As Long
Dim i As Long
Dim n As Long

Dim lng_PART_DISPOSAL_ID As Long
Dim lng_PART_P126_ID As Long
Dim lng_BUDGET_YEAR As Long
Dim lng_DOC_NO As Long
Dim lng_doc_date As Long
Dim lng_P126_DOC_NO As Long
Dim lng_P126_DOC_DATE As Long
Dim lng_DOC_STATUS As Long
Dim lng_DISPOSAL_DATE As Long
Dim out_PART_DISPOSAL_ID As String
Dim out_PART_P126_ID As String
Dim out_BUDGET_YEAR As String
Dim out_DOC_NO As String
Dim out_DOC_DATE As String
Dim out_P126_DOC_NO As String
Dim out_P126_DOC_DATE As String
Dim out_DOC_STATUS As String
Dim out_DISPOSAL_DATE As String
Dim blnEOF As Boolean

   pInSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pInSASD) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pInSASD, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pInSASD, "DISPOSAL_METHOD_ID", gConstDISPOSAL_METHOD_ID_1) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pInSASD, "LIKE_P126_DOC_NO", sLikeDocNo) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pInSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Len(sBudgetYear) > 0 Then
      If Not modUtil.SASDAddVar(gSaSc, pInSASD, "BUDGET_YEAR", sBudgetYear) Then GoTo BEFORE_EXIT
   End If
   If Len(sP126DocNo) > 0 Then
      If Not modUtil.SASDAddVar(gSaSc, pInSASD, "P126_DOC_NO", sP126DocNo) Then GoTo BEFORE_EXIT
   End If
   If Len(sDateFrom) > 0 Then
      If Not modUtil.SASDAddVar(gSaSc, pInSASD, "P126_DOC_DATE_FROM", sDateFrom) Then GoTo BEFORE_EXIT
   End If
   If Len(sDateTo) > 0 Then
      If Not modUtil.SASDAddVar(gSaSc, pInSASD, "P126_DOC_DATE_TO", sDateTo) Then GoTo BEFORE_EXIT
   End If
   mServiceName = "E8_SrhPartDisposalP126"
   If Not modUtil.CallService(gSaSc, mServiceName, pInSASD, pOutSASD, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If pOutSASD <= 0 Then
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
      Call EndProgram
      GoTo BEFORE_EXIT
   End If
   
   s = gSaSc.SASDGetValue(pOutSASD, RET_CODE)
   r = val(s)
   If r = RET_DATA_NOT_FOUND Then
      mCArray.Clear
      mCGridEx.Rebind
      LoadData = True
      Call GetResMsg(0, GetMsg(No_Data_Found), , vbInformation, MSG_TITLE_INFORMATION)
      GoTo BEFORE_EXIT
   End If
   If r >= RET_INVALID_NOT_NULL Then
      s = gSaSc.SASDGetValue(pOutSASD, RET_MSG)
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , s, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
   
 lng_BUDGET_YEAR = 1
 lng_PART_DISPOSAL_ID = 1
 lng_PART_P126_ID = 1
 lng_BUDGET_YEAR = 1
 lng_DOC_NO = 1
 lng_doc_date = 1
 lng_P126_DOC_NO = 1
 lng_P126_DOC_DATE = 1
 lng_DOC_STATUS = 1
 lng_DISPOSAL_DATE = 1
 
 out_PART_DISPOSAL_ID = SASDGetValue(gSaSc, pOutSASD, "PART_DISPOSAL_ID")
 out_PART_P126_ID = SASDGetValue(gSaSc, pOutSASD, "PART_P126_ID")
 out_BUDGET_YEAR = SASDGetValue(gSaSc, pOutSASD, "BUDGET_YEAR")
 out_DOC_NO = SASDGetValue(gSaSc, pOutSASD, "DOC_NO")
 out_DOC_DATE = SASDGetValue(gSaSc, pOutSASD, "DOC_DATE")
 out_P126_DOC_NO = SASDGetValue(gSaSc, pOutSASD, "P126_DOC_NO")
 out_P126_DOC_DATE = SASDGetValue(gSaSc, pOutSASD, "P126_DOC_DATE")
 out_DOC_STATUS = SASDGetValue(gSaSc, pOutSASD, "DOC_STATUS")
 out_DISPOSAL_DATE = SASDGetValue(gSaSc, pOutSASD, "DISPOSAL_DATE")

   s = gSaSc.SASDGetValue(pOutSASD, ROW_COUNT)
   n = val(s)
   mCArray.Clear
   ReDim pData(CONST_COL_COUNT - 1) As String
   For i = 0 To n - 1
      pData(CONST_BUDGET_YEAR) = Trim$(GetParam(out_BUDGET_YEAR, lng_BUDGET_YEAR, blnEOF))
      pData(CONST_DOC_NO) = Trim$(GetParam(out_DOC_NO, lng_DOC_NO, blnEOF))
      pData(CONST_DOC_DATE) = ThaiDate(Trim$(GetParam(out_DOC_DATE, lng_doc_date, blnEOF)))
      pData(CONST_P126_DOC_NO) = Trim$(GetParam(out_P126_DOC_NO, lng_P126_DOC_NO, blnEOF))
      pData(CONST_P126_DOC_DATE) = ThaiDate(Trim$(GetParam(out_P126_DOC_DATE, lng_P126_DOC_DATE, blnEOF)))
      pData(CONST_DOC_STATUS) = Trim$(GetParam(out_DOC_STATUS, lng_DOC_STATUS, blnEOF))
      pData(CONST_DISPOSAL_DATE) = ThaiDate(Trim$(GetParam(out_DISPOSAL_DATE, lng_DISPOSAL_DATE, blnEOF)))
      pData(CONST_DISPOSAL_ID) = Trim$(GetParam(out_PART_DISPOSAL_ID, lng_PART_DISPOSAL_ID, blnEOF))
      pData(CONST_P126_ID) = Trim$(GetParam(out_PART_P126_ID, lng_PART_P126_ID, blnEOF))
      
      If P126_PART_DOC_STATUS_OPEN = pData(CONST_DOC_STATUS) Then
         pData(CONST_DISPLAY_STATUS) = P126_PART_DOC_STATUS_OPEN_DESC
      ElseIf P126_PART_DOC_STATUS_CLOSE = pData(CONST_DOC_STATUS) Then
         pData(CONST_DISPLAY_STATUS) = P126_PART_DOC_STATUS_CLOSE_DESC
      ElseIf P126_PART_DOC_STATUS_CANCEL = pData(CONST_DOC_STATUS) Then
         pData(CONST_DISPLAY_STATUS) = P126_PART_DOC_STATUS_CANCEL_DESC
      End If
      
      mCArray.Add pData
   Next

   mCGridEx.Rebind
   LoadData = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pInSASD, pOutSASD)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pInSASD, pOutSASD)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub cmdOk_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If mCArray.ItemCount > 0 Then
      mSelectedIndex = grdEX.Row - 1
      mDialogResult = vbOK
      Unload Me
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOk_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdEX_DblClick()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   mLock.UnlockUI
   Call cmdOk_Click

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdEX_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

Dim sBudgetYear As String
Dim sP126DocNo As String
Dim sLikeDocNo As String
Dim sDateFrom As String
Dim sDateTo As String

   If Not ValidateData(sBudgetYear, sP126DocNo, sLikeDocNo, sDateFrom, sDateTo) Then GoTo BEFORE_EXIT
   If Not LoadData(sBudgetYear, sP126DocNo, sLikeDocNo, sDateFrom, sDateTo) Then
      Call CHECK_ENABLED_UI(Me, False, cmdExit.name)
      GoTo BEFORE_EXIT
   End If

   If grdEX.enabled Then
      mLock.UnlockUI
      If grdEX.ItemCount > 0 Then
         grdEX.SetFocus
         grdEX.Row = 1
         cmdOk.enabled = True
      Else
         cmdOk.enabled = False
         If Trim$(txtBUDGET_YEAR.Text) <> "" Then
            txtBUDGET_YEAR.SetFocus
         ElseIf Trim$(txtP126_DOC_NO.Text) <> "" Then
            txtP126_DOC_NO.SetFocus
         End If
      End If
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

Private Function ValidateData(ByRef sYear As String, ByRef sP126DocNo As String, ByRef sLikeDocNo As String, ByRef sDateFrom As String, ByRef sDateTo As String) As Boolean
On Error GoTo ErrHandle
Dim isAllEmpty As Boolean

   isAllEmpty = True

   If Not Validate_Year(txtBUDGET_YEAR, False) Then
      mLock.UnlockUI
      txtBUDGET_YEAR.SetFocus
      GoTo BEFORE_EXIT
   End If
   sYear = txtBUDGET_YEAR.Text
   If Len(sYear) > 0 Then
      isAllEmpty = False
   End If

   If Trim(txtP126_DOC_NO.Text) <> "" Then
      sP126DocNo = ReplaceStarWithPercent(txtP126_DOC_NO.Text, sLikeDocNo)
   Else
      sLikeDocNo = "N"
   End If
   If Len(sP126DocNo) > 0 Then
      isAllEmpty = False
   End If
   
   sDateFrom = ""
   If MskDate(0) = gConstMskDate And MskDate(1) <> gConstMskDate Then
      ValidateData = False
      MsgBox GetMsg(Missing_Data, "วันที่พ.1-26"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.enabled = True
      If MskDate(0).enabled And MskDate(0).Visible Then
         MskDate(0).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   If MskDate(0).Text <> gConstMskDate Then
      If Not Validate_Date(MskDate(0).Text) Then
         ValidateData = False
         MsgBox GetMsg(Invalid_Data, "วันที่พ.1-26"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.enabled = True
         If MskDate(0).enabled And MskDate(0).Visible Then
            MskDate(0).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      sDateFrom = DateDMY2YMD(MskDate(0).Text)
   End If
   If Len(sDateFrom) > 0 Then
      isAllEmpty = False
   End If
   
   sDateTo = ""
   If MskDate(1).Text <> gConstMskDate Then
      If Not Validate_Date(MskDate(1).Text) Then
         ValidateData = False
         MsgBox GetMsg(Invalid_Data, "ถึงวันที่"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.enabled = True
         If MskDate(1).enabled And MskDate(1).Visible Then
            MskDate(1).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      sDateTo = DateDMY2YMD(MskDate(1).Text)
   End If
   If Len(sDateTo) > 0 Then
      isAllEmpty = False
   End If

   If Not ValidateDateRange(MskDate(0).Text, MskDate(1).Text, "วันที่พ.1-26 (จาก)", "วันที่พ.1-26 (ถึง)") Then
      mLock.UnlockUI
      If MskDate(0).enabled And MskDate(0).Visible Then MskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If

   If isAllEmpty Then
      Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtBUDGET_YEAR.SetFocus
      GoTo BEFORE_EXIT
   End If

   ValidateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function


