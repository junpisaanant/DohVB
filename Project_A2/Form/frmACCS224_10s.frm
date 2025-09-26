VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS224_10s 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "ข้อมูลการขอเบิกเงิน [ACCS224_10s]"
   ClientHeight    =   5445
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   8175
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5445
   ScaleWidth      =   8175
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   30
      TabIndex        =   8
      Top             =   5010
      Width           =   1215
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   6930
      TabIndex        =   9
      Top             =   5010
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1185
      Left            =   30
      TabIndex        =   10
      Top             =   90
      Width           =   8115
      Begin VB.CommandButton cmdCalenReq 
         Height          =   315
         Index           =   1
         Left            =   5160
         Picture         =   "frmACCS224_10s.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   660
         Width           =   375
      End
      Begin VB.CommandButton cmdCalenReq 
         Height          =   315
         Index           =   0
         Left            =   2460
         Picture         =   "frmACCS224_10s.frx":0700
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   660
         Width           =   375
      End
      Begin EMS.SmartTextBox txtReqNo 
         Height          =   315
         Left            =   1290
         TabIndex        =   0
         Top             =   300
         Width           =   1935
         _extentx        =   3413
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         maxlength       =   10
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmACCS224_10s.frx":0E00
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   375
         Left            =   6720
         TabIndex        =   5
         Top             =   180
         Width           =   1275
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   375
         Left            =   6720
         TabIndex        =   6
         Top             =   660
         Width           =   1275
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   0
         Left            =   1290
         TabIndex        =   1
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   1
         Left            =   3975
         TabIndex        =   3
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
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3555
         TabIndex        =   13
         Top             =   720
         Width           =   300
      End
      Begin VB.Label lblPVDate 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ฏีกา"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   -465
         TabIndex        =   12
         Top             =   720
         Width           =   1650
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่ฏีกา"
         Height          =   195
         Left            =   180
         TabIndex        =   11
         Top             =   360
         Width           =   1005
      End
   End
   Begin GridEX20.GridEX grdData 
      Height          =   3675
      Left            =   30
      TabIndex        =   7
      Top             =   1290
      Width           =   8115
      _ExtentX        =   14314
      _ExtentY        =   6482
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
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmACCS224_10s.frx":0E2C
      FormatStyle(2)  =   "frmACCS224_10s.frx":0F88
      FormatStyle(3)  =   "frmACCS224_10s.frx":1038
      FormatStyle(4)  =   "frmACCS224_10s.frx":10EC
      FormatStyle(5)  =   "frmACCS224_10s.frx":11C4
      FormatStyle(6)  =   "frmACCS224_10s.frx":127C
      ImageCount      =   0
      PrinterProperties=   "frmACCS224_10s.frx":135C
   End
End
Attribute VB_Name = "frmACCS224_10s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As ClsLockUI
Private Const MODULE_NAME = "frmACCS224_10s"
Private Const SCREEN_ID = "ACCS224_10s"
Private Const TITLE_NAME = "ข้อมูลการขอเบิกเงิน"
Private CountAct As Long

Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Dim blnEOF As Boolean
Dim m_CANCEL As Boolean
Private mReqId As String
Private mReqNo As String
Private mReqAmt As String
Private mReqDate As String
Private mReqName As String
Private mDocNo As String
Private mReqBgYear As String
Private mBudgetYear As String

Private sCode As String

Private Enum COL
   C_REQ_ID = 0
   C_REQ_DATE
   C_REQ_NO
   C_DOC_NO
   C_REQ_NAME
   C_REQ_AMT
   C_TRANSFERRED_BG_YEAR
   C_COUNT
End Enum

Public Property Let BudgetYear(val As String)
    mBudgetYear = val
End Property

Public Property Get ReqId() As String
   ReqId = mReqId
End Property

Public Property Get ReqNo() As String
   ReqNo = mReqNo
End Property

Public Property Get ReqAmt() As String
   ReqAmt = mReqAmt
End Property

Public Property Get ReqDate() As String
   ReqDate = mReqDate
End Property

Public Property Get ReqName() As String
   ReqName = mReqName
End Property

Public Property Get DocNo() As String
   DocNo = mDocNo
End Property

Public Property Get RequestBgYear() As String
   RequestBgYear = mReqBgYear
End Property

Public Property Get SelectCancel() As Boolean
   SelectCancel = m_CANCEL
End Property

Private Sub cmdCalenReq_Click(Index As Integer)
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
   Call gErrhandler.LogError(MODULE_NAME, "cmdCalenReq_Click")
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
   
   Call ClearField

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   m_CANCEL = True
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

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle

   If mCArray.ItemCount > 0 Then
      mReqId = mCArray(grdData.row, COL.C_REQ_ID)
      mReqNo = mCArray(grdData.row, COL.C_REQ_NO)
      mReqDate = mCArray(grdData.row, COL.C_REQ_DATE)
      mReqName = mCArray(grdData.row, COL.C_REQ_NAME)
      mDocNo = mCArray(grdData.row, COL.C_DOC_NO)
      mReqAmt = mCArray(grdData.row, COL.C_REQ_AMT)
      mReqBgYear = mCArray(grdData.row, COL.C_TRANSFERRED_BG_YEAR)
      m_CANCEL = False
      Call DoExit
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSelect_Click")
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
   
   If Not LoadData Then
      Call ClearData
      Call ClearGrid
      cmdSelect.Enabled = False
   Else
      cmdSelect.Enabled = True
      Call ClearData
   End If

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
   Dim i As Integer

   Set mLock = New ClsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   Me.tag = SCREEN_ID

   Call InitForm_Style(Me, True, True)
   Call initGrid

   For i = 0 To cmdCalenReq.count - 1
      cmdCalenReq(i).Picture = LoadResPicture("CALENDAR", 0)
   Next i
   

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
   err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสอ้างอิงฏีกา", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ฏีกา", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ฏีกา", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เอกสารอ้างอิง", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จ่ายให้", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบประมาณที่ได้รับเงินโอน", 0, jgexAlignCenter, , , False)
   
   m_TotalWidth = 20
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   Call mCArray.Init(COL.C_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   
   cmdSelect.Enabled = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim rowCount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim pCode As String
Dim pMsg As String
Dim cls As clsPipeData
Dim sReqDateFr As String
Dim sReqDateTo As String

   LoadData = False
   If mCArray.ItemCount > 0 Then: mCArray.Clear

   'Validate
   If Not ValidateData Then GoTo BEFORE_EXIT
   'get data

   sReqDateFr = DateDMY2YMD(mskDate(0).Text)
   sReqDateTo = DateDMY2YMD(mskDate(1).Text)
   If Len(sReqDateTo) = 0 And Len(sReqDateFr) > 0 Then
      sReqDateTo = sReqDateFr
      mskDate(1).Text = mskDate(0).Text
   End If
  

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", gUser.ORG_CENTER) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REQ_NO", Trim$(txtReqNo.Text)) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REQ_DATE_FR", sReqDateFr) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REQ_DATE_TO", sReqDateTo) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SRH_OPTION", "L") Then: GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "A2_LstRequestForRcp", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then: GoTo BEFORE_EXIT

   rowCount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))

   Set cls = New clsPipeData

   If Not cls.Init(gSaSc, ColumnPipe, rowCount, COL.C_COUNT, rcode) Then GoTo BEFORE_EXIT

   ReDim pData(COL.C_COUNT - 1) As String

   Call cls.SetValue(COL.C_REQ_ID, "REQ_ID")
   Call cls.SetValue(COL.C_REQ_DATE, "REQ_DATE")
   Call cls.SetValue(COL.C_REQ_NO, "REQ_NO")
   Call cls.SetValue(COL.C_DOC_NO, "DOC_NO")
   Call cls.SetValue(COL.C_REQ_NAME, "REQ_NAME")
   Call cls.SetValue(COL.C_REQ_AMT, "REQ_AMT")
   Call cls.SetValue(COL.C_TRANSFERRED_BG_YEAR, "TRANSFERRED_BG_YEAR")
   
   For i = 0 To rowCount - 1
      pData(COL.C_REQ_ID) = cls.GetValue(COL.C_REQ_ID)
      pData(COL.C_REQ_DATE) = ThaiDate(cls.GetValue(COL.C_REQ_DATE))
      pData(COL.C_REQ_NO) = cls.GetValue(COL.C_REQ_NO)
      pData(COL.C_DOC_NO) = cls.GetValue(COL.C_DOC_NO)
      pData(COL.C_REQ_NAME) = cls.GetValue(COL.C_REQ_NAME)
      pData(COL.C_REQ_AMT) = Format_Money(cls.GetValue(COL.C_REQ_AMT))
      pData(COL.C_TRANSFERRED_BG_YEAR) = cls.GetValue(COL.C_TRANSFERRED_BG_YEAR)
      
      mCArray.Add pData
   Next i
   
   LoadData = True

BEFORE_EXIT:
   mCGridEx.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEx = Nothing
   Set mCArray = Nothing
   Set frmACCS224_10s = Nothing
   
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
   
   If mCArray.ItemCount > 0 Then
      mReqId = mCArray(grdData.row, COL.C_REQ_ID)
      mReqNo = mCArray(grdData.row, COL.C_REQ_NO)
      mReqDate = mCArray(grdData.row, COL.C_REQ_DATE)
      mReqName = mCArray(grdData.row, COL.C_REQ_NAME)
      mDocNo = mCArray(grdData.row, COL.C_DOC_NO)
      mReqAmt = mCArray(grdData.row, COL.C_REQ_AMT)
      m_CANCEL = False
      Call DoExit
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control

   txtReqNo.Text = ""
   mskDate(0).Text = gConstMskDate
   mskDate(1).Text = gConstMskDate

   Call ClearGrid
   Call ClearData
   cmdSelect.Enabled = False

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   Dim enErrType As Enum_ErrorType

   ValidateData = False
       
   'เงื่อนไขวันที่ฏีกา
   If Not AccValidate_Date_FromTo_Ex(mskDate(0), mskDate(1), "วันที่ฏีกา (จาก)", "วันที่ฏีกา (ถึง)", enErrType) Then
      mLock.UnlockUI
      Select Case enErrType
         Case ERR_TYPE_FROM
            If mskDate(0).Enabled And mskDate(0).Visible Then
               mskDate(0).SetFocus
            End If
         Case ERR_TYPE_TO
            If mskDate(1).Enabled And mskDate(1).Visible Then
               mskDate(1).SetFocus
            End If
      End Select
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Sub ClearData()
      mReqId = ""
      mReqNo = ""
      mReqDate = ""
      mReqName = ""
      mDocNo = ""
End Sub

Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtHiglight_GotFocus(txtbx As SmartTextBox)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SetHighLightTextBox(txtbx)

   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtHiglight_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_GotFocus(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SetHighLightMaskEdBox(mskDate(Index))

   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearGrid()
      
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEx.Rebind
   End If

End Sub

Private Sub txtReqNo_Change()
On Error GoTo ErrHandle
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtReqNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


