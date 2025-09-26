VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS218 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาข้อมูลใบแจ้งหนี้ที่มีสถานะการนำส่งเงินเกิน [ACCS265]"
   ClientHeight    =   5910
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   9270
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5910
   ScaleWidth      =   9270
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   7950
      TabIndex        =   7
      Top             =   5460
      Width           =   1215
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   30
      TabIndex        =   6
      Top             =   5460
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   5430
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   9255
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   1515
         Left            =   60
         TabIndex        =   1
         Top             =   30
         Width           =   9165
         Begin VB.ComboBox cboDocType 
            Height          =   315
            Left            =   1380
            Style           =   2  'Dropdown List
            TabIndex        =   15
            Top             =   1080
            Width           =   1950
         End
         Begin VB.ComboBox cboRenterType 
            Height          =   315
            Left            =   1380
            Style           =   2  'Dropdown List
            TabIndex        =   9
            Top             =   720
            Width           =   1950
         End
         Begin VB.CommandButton cmdRenter 
            Caption         =   "..."
            Enabled         =   0   'False
            Height          =   315
            Left            =   4050
            TabIndex        =   8
            Top             =   720
            Width           =   375
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   345
            Left            =   7770
            TabIndex        =   3
            Top             =   300
            Width           =   1215
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   345
            Left            =   7770
            TabIndex        =   2
            Top             =   680
            Width           =   1215
         End
         Begin EMS.SmartTextBox txtRenterName 
            Height          =   315
            Left            =   4440
            TabIndex        =   10
            TabStop         =   0   'False
            Top             =   720
            Width           =   3180
            _ExtentX        =   5609
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtRenterCode 
            Height          =   315
            Left            =   3330
            TabIndex        =   11
            Top             =   720
            Width           =   705
            _ExtentX        =   1244
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   5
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
         Begin EMS.SmartTextBox txtBudgetyear 
            Height          =   315
            Left            =   1980
            TabIndex        =   14
            TabStop         =   0   'False
            Top             =   330
            Width           =   705
            _ExtentX        =   1244
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   0
            MaxLength       =   5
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
         Begin VB.Label lblBgYear 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H80000013&
            BackStyle       =   0  'Transparent
            Caption         =   "ค่าเช่าประจำปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   180
            TabIndex        =   13
            Top             =   390
            Width           =   1740
         End
         Begin VB.Label lblDivision 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H80000013&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้เช่า"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   960
            TabIndex        =   12
            Top             =   780
            Width           =   360
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประเภทเอกสาร"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   240
            TabIndex        =   5
            Top             =   1140
            Width           =   1080
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   3780
         Left            =   60
         TabIndex        =   4
         Top             =   1590
         Width           =   9135
         _ExtentX        =   16113
         _ExtentY        =   6668
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         PreviewRowLines =   3
         TabKeyBehavior  =   1
         HeaderStyle     =   2
         MethodHoldFields=   -1  'True
         SelectionStyle  =   1
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         ItemCount       =   1
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmACCS218.frx":0000
         FormatStyle(2)  =   "frmACCS218.frx":015C
         FormatStyle(3)  =   "frmACCS218.frx":020C
         FormatStyle(4)  =   "frmACCS218.frx":02C0
         FormatStyle(5)  =   "frmACCS218.frx":0398
         FormatStyle(6)  =   "frmACCS218.frx":0450
         FormatStyle(7)  =   "frmACCS218.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS218.frx":0550
      End
   End
End
Attribute VB_Name = "frmACCS218"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmACCS218"
Private Const SCREEN_ID = "ACCS218"
Private Const TITLE_NAME = "ค้นหาข้อมูลใบแจ้งหนี้ที่มีสถานะการนำส่งเงินเกิน"

Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private mLock As ClsLockUI
Private iMode As Enum_ScrMode
Private mClsRenter As clsRenter
Private Enum COL
   RENT_BUDGET_YEAR
   RENT_YEAR_MONTH
   INV_DOC_DATE
   INV_DOC_NO
   doc_no
   AMT
   SEND_AMT
   dif_amt
   RB_WD_ID
   count
End Enum
Private mInvNo As String
Private mRbWDId As String
Private mDocType As String

Private mCancel As Boolean
Private mBudgetYear As String
Private mRevenueTypeId As String

Public Property Let pBudgetYear(val As String)
   mBudgetYear = val
End Property

Public Property Let pRevenueTypeId(val As String)
   mRevenueTypeId = val
End Property

Public Property Get pCancel() As Boolean
   pCancel = mCancel
End Property

Public Property Get pInvNo() As String
   pInvNo = mInvNo
End Property

Public Property Get pRbWdId() As String
   pRbWdId = mRbWDId
End Property

Public Property Get pDocType() As String
   pDocType = mInvNo
End Property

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

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่าประจำปีงบประมาณ", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่าเดือน / ปี", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เอกสาร", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เอกสาร", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่หนังสือ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่แจ้งหนี้", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่นำส่ง", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่นำส่งเกิน", 4, jgexAlignRight)
   
   
   m_TotalWidth = 17
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 350)
   
   Call mCArray.Init(COL.count)
   
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim enumErr As Enum_ErrorType
   ValidateData = False
        
  If Not AccValidate_BudgetYear(txtBudgetyear.Text, lblBgYear.Caption, True) Then
    mLock.UnlockUI
    If txtBudgetyear.Visible And txtBudgetyear.Enabled Then
       txtBudgetyear.SetFocus
    End If
    GoTo BEFORE_EXIT
End If

If val(Trim$(txtBudgetyear.Text)) > val(mBudgetYear) Then
    MsgBox lblBgYear.Caption & " ต้องไม่มากกว่าปีงบประมาณที่ขอถอนคืน " & mBudgetYear, vbExclamation, MSG_TITLE_EXCLAMATION
    mLock.UnlockUI
    If txtBudgetyear.Visible And txtBudgetyear.Enabled Then
       txtBudgetyear.SetFocus
    End If
    GoTo BEFORE_EXIT
End If
        
   If Not AccValidate_Renter_Ex(cboRenterType, txtRenterCode, txtRenterName, "ผู้เช่า", mClsRenter, enumErr, False) Then
      mLock.UnlockUI
      If enumErr = ERR_TYPE_FROM Then
         cboRenterType.SetFocus
      Else
         txtRenterCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
      
   ValidateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function
'==================================== Event ====================================

Private Sub cboDocType_Change()
   On Error GoTo ErrHandle
   
      Call ClearGrid
BEFORE_EXIT:
      Exit Sub
ErrHandle:
      Call gErrhandler.LogError(MODULE_NAME, "cboDocType_Change")
      MsgBox gErrhandler.LastErrMsg
      If Not gErrhandler.WriteErrorStackTrace() Then
         MsgBox gErrhandler.ErrorStack
      End If
End Sub

Private Sub cboDocType_Click()
On Error GoTo ErrHandle

   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboDocType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboRenterType_Change()
   On Error GoTo ErrHandle
   
'   txtRenterCode.tag = ""
'   txtRenterCode.Text = ""
'   txtRenterName.Text = ""
   Call ClearGrid
   
    If cboRenterType.listindex = 4 Then
      txtRenterCode.Text = ""
      txtRenterCode.tag = ""
      txtRenterCode.Locked = True
      cmdRenter.Enabled = False
      txtRenterCode.Text = ""
   Else
      txtRenterCode.Locked = False
      cmdRenter.Enabled = True
   End If
   
BEFORE_EXIT:
      Exit Sub
ErrHandle:
      Call gErrhandler.LogError(MODULE_NAME, "cboRenterType_Click")
      MsgBox gErrhandler.LastErrMsg
      If Not gErrhandler.WriteErrorStackTrace() Then
         MsgBox gErrhandler.ErrorStack
      End If
End Sub

Private Sub cboRenterType_Click()
   On Error GoTo ErrHandle

   Call ClearGrid
   
    If cboRenterType.listindex = 4 Then
      txtRenterCode.Text = ""
      txtRenterCode.tag = ""
      txtRenterCode.Locked = True
      cmdRenter.Enabled = False
      txtRenterCode.Text = ""
   Else
      txtRenterCode.Locked = False
      cmdRenter.Enabled = True
   End If
   
BEFORE_EXIT:
      Exit Sub
ErrHandle:
      Call gErrhandler.LogError(MODULE_NAME, "cboRenterType_Click")
      MsgBox gErrhandler.LastErrMsg
      If Not gErrhandler.WriteErrorStackTrace() Then
         MsgBox gErrhandler.ErrorStack
      End If
End Sub

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   Me.Hide
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle
 
  Dim ctrl As control
   If Not mLock.LockUI Then
      Exit Sub
   End If

   
   For Each ctrl In Me.Controls
      If ctrl.name <> txtBudgetyear.name Then Call ClearControlData(ctrl)
   Next ctrl
   
   mCArray.Clear
   mCGridEx.Rebind
   
   cboDocType.listindex = 0
   cboRenterType.listindex = 4
   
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

Private Sub cmdRenter_Click()
On Error GoTo ErrHandle

   Call OnCmdRenterClick(txtRenterCode, txtRenterName, cboRenterType, mClsRenter)
   If mClsRenter Is Nothing Then GoTo BEFORE_EXIT
   txtRenterCode.tag = mClsRenter.gRenterID
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdRenter_Click")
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
   cmdSelect.Enabled = A2_LstRentBide
   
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

Private Function AddVar(pSASD As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim sDocType As String
Dim sRENTER_TYPE As String
   
   
   
   Select Case cboRenterType.listindex
      Case 0
         sRENTER_TYPE = RENTER_TYPE_CODE_A
      Case 1
         sRENTER_TYPE = RENTER_TYPE_CODE_B
      Case 2
         sRENTER_TYPE = RENTER_TYPE_CODE_C
      Case 3
         sRENTER_TYPE = RENTER_TYPE_CODE_D
      Case Else
         sRENTER_TYPE = ""
   End Select
   
   Select Case cboDocType.listindex
      Case 0: sDocType = ""
      Case 1: sDocType = "I"
      Case 2: sDocType = "D"
      Case 3: sDocType = "C"
      Case Else: sDocType = ""
   End Select

   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", txtBudgetyear.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_TYPE", sDocType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENTER_ID", txtRenterCode.tag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENTER_TYPE", sRENTER_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REVENUE_TYPE_ID", mRevenueTypeId) Then GoTo BEFORE_EXIT
   
   AddVar = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVar")
   err.Raise gErrhandler.LastErrNo, "AddVar", gErrhandler.LastErrMsg
End Function

Private Function A2_LstRentBide() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim sData As String
   Dim i As Long
   Dim pCode As String
   Dim cls As clsPipeData
   Dim pData() As String
     
   A2_LstRentBide = False
   pSASD = gSaSc.SASDAlloc
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A2_LstRentBide", pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   mCArray.Clear
   RowCount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, ColumnPipe, RowCount, COL.count, rcode)
   Call cls.SetValue(COL.RB_WD_ID, "RB_WD_ID")
   Call cls.SetValue(COL.INV_DOC_NO, "INV_DOC_NO")
   Call cls.SetValue(COL.INV_DOC_DATE, "INV_DOC_DATE")
   Call cls.SetValue(COL.doc_no, "DOC_NO")
   Call cls.SetValue(COL.AMT, "AMT")
   Call cls.SetValue(COL.SEND_AMT, "SEND_AMT")
   Call cls.SetValue(COL.dif_amt, "DIF_AMT")
   Call cls.SetValue(COL.RENT_BUDGET_YEAR, "RENT_BUDGET_YEAR")
   Call cls.SetValue(COL.RENT_YEAR_MONTH, "RENT_YEAR_MONTH")

   For i = 0 To RowCount - 1
      ReDim pData(0 To COL.count) As String
      pData(COL.RB_WD_ID) = cls.GetValue(COL.RB_WD_ID)
      pData(COL.INV_DOC_NO) = cls.GetValue(COL.INV_DOC_NO)
      pData(COL.INV_DOC_DATE) = ThaiDate(cls.GetValue(COL.INV_DOC_DATE))
      pData(COL.doc_no) = cls.GetValue(COL.doc_no)
      pData(COL.AMT) = Format_Money(cls.GetValue(COL.AMT))
      pData(COL.SEND_AMT) = Format_Money(cls.GetValue(COL.SEND_AMT))
      pData(COL.dif_amt) = Format_Money(cls.GetValue(COL.dif_amt))
      pData(COL.RENT_BUDGET_YEAR) = cls.GetValue(COL.RENT_BUDGET_YEAR)
      pData(COL.RENT_YEAR_MONTH) = cls.GetValue(COL.RENT_YEAR_MONTH)
      mCArray.Add pData
   Next i
   
   A2_LstRentBide = True
   
BEFORE_EXIT:
   mCGridEx.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_LstRentBide")
   err.Raise gErrhandler.LastErrNo, "A2_LstRentBide", gErrhandler.LastErrMsg
End Function

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle
   
   Call SelectData
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSelect_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New ClsLockUI
   Call mLock.Init(Me)
   
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   
   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"
   
   Call InitForm_Style(Me, True, True)
   Call initGrid
   Call SET_UI
   mCancel = True
   txtBudgetyear.Text = mBudgetYear
   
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

Private Sub SET_UI()
On Error GoTo ErrHandle
   
   Dim i As Integer
   
   Set mClsRenter = New clsRenter
   
   cmdSelect.Enabled = False
   txtBudgetyear.Text = mBudgetYear
   
   cboDocType.Clear
   Call cboDocType.AddItem("ทั้งหมด")
   Call cboDocType.AddItem("แจ้งหนี้ค่าเช่า")
   Call cboDocType.AddItem("เพิ่มหนี้ค่าเช่า")
   Call cboDocType.AddItem("ลดหนี้ค่าเช่า")
   cboDocType.listindex = 0
   
   cboRenterType.Clear
   cboRenterType.AddItem RENTER_TYPE_DESC_A
   cboRenterType.AddItem RENTER_TYPE_DESC_B
   cboRenterType.AddItem RENTER_TYPE_DESC_C
   cboRenterType.AddItem RENTER_TYPE_DESC_D
   cboRenterType.AddItem "ทั้งหมด"
   cboRenterType.listindex = 4
   
   
'   Call initComboRenterType(cboRenterType)
    
   Call SetSmartTextBoxProperty(txtBudgetyear, i, True, eNumberOnly, 4)
   Call SetCtrlProperty(cboRenterType, i)
   Call SetSmartTextBoxProperty(txtRenterCode, i, , , 5)
   Call SetCtrlProperty(cmdRenter, i)
   Call SetSmartTextBoxProperty(txtRenterName, i, True)
   Call SetCtrlProperty(cboDocType, i)
   Call SetCtrlProperty(cmdSearch, i)
   Call SetCtrlProperty(cmdClear, i)
   Call SetCtrlProperty(grdData, i)
   Call SetCtrlProperty(cmdSelect, i)
   Call SetCtrlProperty(cmdCancel, i)
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SET_UI")
   err.Raise gErrhandler.LastErrNo, "SET_UI", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEx.Rebind
   End If
   cmdSelect.Enabled = False
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clearGrid")
   err.Raise gErrhandler.LastErrNo, "clearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SelectData()
On Error GoTo ErrHandle
   
   If mCArray.ItemCount <= 0 Or grdData.row < 1 Then GoTo BEFORE_EXIT
   mRbWDId = mCArray(grdData.row, COL.RB_WD_ID)
   mInvNo = mCArray(grdData.row, COL.INV_DOC_NO)
   
   Me.Hide
   mCancel = False
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectData")
   err.Raise gErrhandler.LastErrNo, "SelectData", gErrhandler.LastErrMsg
End Sub

Private Sub grdData_DblClick()
On Error GoTo ErrHandle
   Call SelectData
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRenterCode_Change()
On Error GoTo ErrHandle

   txtRenterName.Text = ""
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRenterCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub OnGetRenter()
On Error GoTo ErrHandle
   

   
   If Not AccGetRenter(cboRenterType, txtRenterCode, txtRenterName, mClsRenter) Then GoTo BEFORE_EXIT
   txtRenterCode.tag = mClsRenter.gRenterID
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnGetRenter")
   err.Raise gErrhandler.LastErrNo, "OnGetRenter", gErrhandler.LastErrMsg
End Sub

Private Sub txtRenterCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   Call OnGetRenter
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRenterCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
