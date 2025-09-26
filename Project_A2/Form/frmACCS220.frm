VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS220 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ข้อมูลการนำส่งเงิน"
   ClientHeight    =   5745
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   9105
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5745
   ScaleWidth      =   9105
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1480
      Left            =   60
      TabIndex        =   2
      Top             =   0
      Width           =   8985
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   365
         Left            =   7290
         TabIndex        =   6
         Top             =   280
         Width           =   1215
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   365
         Left            =   7290
         TabIndex        =   5
         Top             =   690
         Width           =   1215
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   1
         Left            =   5430
         Style           =   1  'Graphical
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   1050
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   0
         Left            =   2850
         Style           =   1  'Graphical
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   1050
         Width           =   375
      End
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Left            =   2520
         TabIndex        =   7
         TabStop         =   0   'False
         Top             =   330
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
      Begin EMS.SmartTextBox txtBudgetYear 
         Height          =   315
         Left            =   1725
         TabIndex        =   8
         TabStop         =   0   'False
         Top             =   690
         Width           =   765
         _ExtentX        =   1349
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   0
         Left            =   1725
         TabIndex        =   9
         Top             =   1050
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         AllowPrompt     =   -1  'True
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   1
         Left            =   4230
         TabIndex        =   10
         Top             =   1050
         Width           =   1155
         _ExtentX        =   2037
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         AllowPrompt     =   -1  'True
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtRefDocNo 
         Height          =   315
         Left            =   4230
         TabIndex        =   11
         Top             =   690
         Width           =   2040
         _ExtentX        =   3598
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   10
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
      Begin EMS.SmartTextBox txtOrgCode 
         Height          =   315
         Left            =   1725
         TabIndex        =   17
         TabStop         =   0   'False
         Top             =   330
         Width           =   765
         _ExtentX        =   1349
         _ExtentY        =   556
         Alignment       =   2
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
      Begin VB.Label lblOrg 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "หน่วยงาน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   930
         TabIndex        =   16
         Top             =   390
         Width           =   690
      End
      Begin VB.Label lblBudgetYear 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ปีงบฯ ที่เงินเข้าคลัง"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   315
         TabIndex        =   15
         Top             =   750
         Width           =   1305
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3930
         TabIndex        =   14
         Top             =   1110
         Width           =   180
      End
      Begin VB.Label lblRefDocDate 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่นำส่ง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   945
         TabIndex        =   13
         Top             =   1110
         Width           =   675
      End
      Begin VB.Label lblRefDocNo 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่เอกสารนำส่ง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   2865
         TabIndex        =   12
         Top             =   750
         Width           =   1245
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   7710
      TabIndex        =   1
      Top             =   5280
      Width           =   1335
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   90
      TabIndex        =   0
      Top             =   5280
      Width           =   1335
   End
   Begin GridEX20.GridEX grdData 
      Height          =   3750
      Left            =   60
      TabIndex        =   18
      Top             =   1500
      Width           =   8985
      _ExtentX        =   15849
      _ExtentY        =   6615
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
      FormatStyle(1)  =   "frmACCS220.frx":0000
      FormatStyle(2)  =   "frmACCS220.frx":015C
      FormatStyle(3)  =   "frmACCS220.frx":020C
      FormatStyle(4)  =   "frmACCS220.frx":02C0
      FormatStyle(5)  =   "frmACCS220.frx":0398
      FormatStyle(6)  =   "frmACCS220.frx":0450
      FormatStyle(7)  =   "frmACCS220.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmACCS220.frx":0550
   End
End
Attribute VB_Name = "frmACCS220"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "frmACCS220"
Private Const SCREEN_ID As String = "ACCS220"
Private Const TITLE_NAME As String = "ข้อมูลการนำส่งเงิน"
Private mLock As ClsLockUI

Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private mCOrg As clsOrg
Private MainMode As Enum_ScrMode

Private mSelected As Boolean
Private mRefDocNo As String
Private mBudgetYear As String
Private mFlagFromTransPage As Boolean

Private Enum GCOL
   C_ORDER_NO = 0
   C_SEND_BUDGET_YEAR
   C_TREASURY_RCP_DATE
   C_PAY_IN_NO
   C_SEND_TREASURY_NO
   C_SENDER_NAME
   C_SEND_TREASURY_AMT
   C_STATUS
   C_SEND_TREASURY_ID
   C_COUNT
End Enum

Private mRevenueTypeId As String

Public Property Let P_REBENUETYPE_ID(sVal As String)
   mRevenueTypeId = sVal
End Property
Public Property Let P_FROM_TRANS_PAGE(sFlagFromTransPage As Boolean)
   mFlagFromTransPage = sFlagFromTransPage
End Property

Public Property Let P_BUDGET_YEAR(sBudgetYear As String)
   mBudgetYear = sBudgetYear
End Property
Public Property Get P_SELECTED() As Boolean
   P_SELECTED = mSelected
End Property
Public Property Get P_REF_DOC_NO() As String
   P_REF_DOC_NO = mRefDocNo
End Property

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, True, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบฯ ที่เงินเข้าคลัง", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เงินเข้าคลัง", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ Pay in", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เอกสารนำส่ง", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้นำส่ง", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่นำส่ง", 5, jgexAlignRight)
   
   m_TotalWidth = 30
   
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, GRID_ROW_HEADER_WIDTH)
   Call mCArray.Init(GCOL.C_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initGrid")
   err.Raise gErrhandler.LastErrNo, "initGrid", gErrhandler.LastErrMsg
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sServiceName As String
Dim RowCount As Long
Dim cls As clsPipeData
Dim i As Integer
Dim pData() As String

Dim sOrgID As String
Dim sRevenueTypeID As String
Dim sPayInDateFr As String
Dim sPayInDateTo As String
Dim sDisposalType As String
LoadData = False

   mCArray.Clear
   sServiceName = "A2_LstSendTreasuryWD"
   sOrgID = gUser.ORG_ID
   sPayInDateFr = DateDMY2YMD(mskDate(0).Text)
   sPayInDateTo = DateDMY2YMD(mskDate(1).Text)
      
   Select Case mRevenueTypeId
      Case "3": sDisposalType = "E"
      Case "4": sDisposalType = "P"
      Case "8": sDisposalType = "E"
      Case "9": sDisposalType = "P"
   End Select
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REVENUE_TYPE_ID", mRevenueTypeId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "WD_BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", Trim$(txtBudgetYear.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", sOrgID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DISPOSAL_TYPE", sDisposalType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PAY_IN_DATE_FROM", sPayInDateFr) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PAY_IN_DATE_TO", sPayInDateTo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SEND_TREASURY_NO", txtRefDocNo.Text) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   RowCount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))
   
   Set cls = New clsPipeData
   
   With cls
      Call .Init(gSaSc, ColumnPipe, RowCount, GCOL.C_COUNT, rcode)
      
      Call .SetValue(GCOL.C_SEND_TREASURY_ID, "SEND_TREASURY_ID")
      Call .SetValue(GCOL.C_SEND_BUDGET_YEAR, "SEND_BUDGET_YEAR")
      Call .SetValue(GCOL.C_TREASURY_RCP_DATE, "TREASURY_RCP_DATE")
      Call .SetValue(GCOL.C_PAY_IN_NO, "PAY_IN_NO")
      Call .SetValue(GCOL.C_SEND_TREASURY_NO, "SEND_TREASURY_NO")
      Call .SetValue(GCOL.C_SENDER_NAME, "SENDER_NAME")
      Call .SetValue(GCOL.C_SEND_TREASURY_AMT, "SEND_TREASURY_AMT")
      Call .SetValue(GCOL.C_STATUS, "STATUS")

      ReDim pData(GCOL.C_COUNT) As String
      
      For i = 0 To RowCount - 1
         pData(GCOL.C_ORDER_NO) = i + 1
         pData(GCOL.C_SEND_TREASURY_ID) = .GetValue(GCOL.C_SEND_TREASURY_ID)
         pData(GCOL.C_SEND_BUDGET_YEAR) = .GetValue(GCOL.C_SEND_BUDGET_YEAR)
         pData(GCOL.C_PAY_IN_NO) = .GetValue(GCOL.C_PAY_IN_NO)
         pData(GCOL.C_TREASURY_RCP_DATE) = ThaiDate(.GetValue(GCOL.C_TREASURY_RCP_DATE))
         pData(GCOL.C_SEND_TREASURY_NO) = .GetValue(GCOL.C_SEND_TREASURY_NO)
         pData(GCOL.C_SENDER_NAME) = .GetValue(GCOL.C_SENDER_NAME)
         pData(GCOL.C_SEND_TREASURY_AMT) = Format_Number(.GetValue(GCOL.C_SEND_TREASURY_AMT))
         pData(GCOL.C_STATUS) = .GetValue(GCOL.C_STATUS)
         
         mCArray.Add pData
      Next i
  
   End With
   
   mCGridEx.Rebind

LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function


Private Sub InitCtrlProperty()
On Error GoTo ErrHandle
Dim TabIndex As Integer
  
   Call SetSmartTextBoxProperty(txtOrgCode, TabIndex, True)
   Call SetSmartTextBoxProperty(txtOrgName, TabIndex, True)
   
   Call SetSmartTextBoxProperty(txtBudgetYear, TabIndex, True, eNumberOnly, gMaxLengthBudgetYear)
   
   Call SetSmartTextBoxProperty(txtRefDocNo, TabIndex, , , gMaxLengthDocNo)
   
   Call SetMskEdBoxProperty(mskDate(0), TabIndex, gConstMskDateFormat)
   Call SetCtrlProperty(cmdDate(0), TabIndex)
   
   Call SetMskEdBoxProperty(mskDate(1), TabIndex, gConstMskDateFormat)
   Call SetCtrlProperty(cmdDate(1), TabIndex)
   
   Call SetCtrlProperty(cmdSearch, TabIndex)
   Call SetCtrlProperty(cmdClear, TabIndex)
   
   Call SetCtrlProperty(grdData, TabIndex)
   
   Call SetCtrlProperty(cmdSelect, TabIndex)
   Call SetCtrlProperty(cmdExit, TabIndex)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCtrlProperty")
   err.Raise gErrhandler.LastErrNo, "InitCtrlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle

   txtRefDocNo.Text = ""
   txtBudgetYear.Text = mBudgetYear
   txtOrgName.Text = Format_Org(gUser.org_fullcode)
   txtOrgName.Text = gUser.org_name
   mskDate(0).Text = gConstMskDate
   mskDate(1).Text = gConstMskDate
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle

   If mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   
   mCArray.Clear
   mCGridEx.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
ValidateData = False
   
      
   Dim errType As Enum_ErrorType
     
   If Not AccValidate_BudgetYear(txtBudgetYear.Text, lblBudgetYear.Caption, False) Then
      mLock.UnlockUI
      If txtBudgetYear.Enabled Then txtBudgetYear.SetFocus
      GoTo BEFORE_EXIT
   End If
      
   If Trim$(txtBudgetYear.Text) <> "" Then
         If val(Trim$(txtBudgetYear.Text)) > val(mBudgetYear) Then
            MsgBox lblBudgetYear.Caption & " ต้องไม่มากกว่าปีงบประมาณที่ขอถอนคืน " & mBudgetYear, vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            If txtBudgetYear.Visible And txtBudgetYear.Enabled Then
               txtBudgetYear.SetFocus
            End If
            GoTo BEFORE_EXIT
        End If
   End If
      
   If Not AccValidate_Date_FromTo_Ex(mskDate(0), mskDate(1), "วันที่นำส่ง", "ถึง", , , , errType) Then
      mLock.UnlockUI
      If errType = ERR_TYPE_FROM Then
         mskDate(0).SetFocus
      Else
         mskDate(1).SetFocus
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

Private Sub SetLocalMode(ScrMode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case (ScrMode)
      Case Initial
         grdData.Enabled = False
         cmdSelect.Enabled = False
      Case Ready
         grdData.Enabled = True
         cmdSelect.Enabled = True
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearField
   Call ClearGrid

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

Private Sub cmdDate_Click(Index As Integer)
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
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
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



Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   MainMode = Initial
   Call SetLocalMode(MainMode)

   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not LoadData Then GoTo BEFORE_EXIT
   
   MainMode = Ready
   Call SetLocalMode(MainMode)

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

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub SelectData()
On Error GoTo ErrHandle

   If mCArray.ItemCount <= 0 Or grdData.row < 1 Then GoTo BEFORE_EXIT
   mSelected = True
   mRefDocNo = mCArray(grdData.row, GCOL.C_SEND_TREASURY_NO)
   
   Call DoExit
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectData")
   err.Raise gErrhandler.LastErrNo, "SelectData", gErrhandler.LastErrMsg
End Sub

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
   Call InitForm_Style(Me)
   Call InitCtrlProperty
   Call initGrid
   
   Me.Caption = TITLE_NAME & "[" & SCREEN_ID & "]"
   
   txtBudgetYear.Text = mBudgetYear
   txtOrgCode.Text = Format_OrgAddress(gUser.org_fullcode)
   txtOrgName.Text = gUser.org_name
   cmdSelect.Enabled = False
   
   MainMode = Initial
   Call SetLocalMode(MainMode)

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

   Set frmACCS220 = Nothing
   Set mLock = Nothing
   Set mCGridEx = Nothing
   Set mCArray = Nothing
   
   Set mCOrg = Nothing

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
   Call SelectData
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
   err.Raise gErrhandler.LastErrNo, "grdData_DblClick", gErrhandler.LastErrMsg
End Sub

Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle

   Call ClearGrid

   MainMode = Initial
   Call SetLocalMode(MainMode)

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

   Call ClearGrid
   
   MainMode = Initial
   Call SetLocalMode(MainMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_Change")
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

Private Sub txtRefDocNo_Change()
On Error GoTo ErrHandle

   Call ClearGrid
   
   MainMode = Initial
   Call SetLocalMode(MainMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRefDocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
