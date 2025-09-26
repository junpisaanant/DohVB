VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS219 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ข้อมูลใบบันทึกหลักฐานข้อตกลงซื้อสิ่งของจากการขายทอดตลาด"
   ClientHeight    =   6030
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   8925
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6030
   ScaleWidth      =   8925
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   30
      TabIndex        =   3
      Top             =   5610
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   7530
      TabIndex        =   2
      Top             =   5610
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   5565
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   8925
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   1860
         Left            =   60
         TabIndex        =   4
         Top             =   30
         Width           =   8805
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   7410
            TabIndex        =   21
            Top             =   270
            Width           =   1215
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   7410
            TabIndex        =   20
            Top             =   720
            Width           =   1215
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   1
            Left            =   5610
            Style           =   1  'Graphical
            TabIndex        =   13
            TabStop         =   0   'False
            Top             =   1050
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   0
            Left            =   2970
            Style           =   1  'Graphical
            TabIndex        =   12
            TabStop         =   0   'False
            Top             =   1050
            Width           =   375
         End
         Begin EMS.SmartTextBox txtBudgetYear 
            Height          =   315
            Left            =   1860
            TabIndex        =   5
            TabStop         =   0   'False
            Top             =   690
            Width           =   690
            _ExtentX        =   1217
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
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Left            =   2580
            TabIndex        =   7
            Top             =   330
            Width           =   4320
            _ExtentX        =   7620
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox txtOrgCode 
            Height          =   315
            Left            =   1860
            TabIndex        =   8
            Top             =   330
            Width           =   690
            _ExtentX        =   1217
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   0
            MaxLength       =   6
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
         Begin EMS.SmartTextBox txtRefDocNo 
            Height          =   315
            Left            =   4425
            TabIndex        =   10
            Top             =   690
            Width           =   2475
            _ExtentX        =   4366
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   0
            Left            =   1860
            TabIndex        =   14
            Top             =   1050
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            AllowPrompt     =   -1  'True
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   1
            Left            =   4425
            TabIndex        =   15
            Top             =   1050
            Width           =   1155
            _ExtentX        =   2037
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            AllowPrompt     =   -1  'True
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtBidderName 
            Height          =   315
            Left            =   1860
            TabIndex        =   18
            Top             =   1395
            Width           =   5010
            _ExtentX        =   8837
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin VB.Label lblBidderName 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ผู้ซื้อ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1485
            TabIndex        =   19
            Top             =   1455
            Width           =   300
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4155
            TabIndex        =   17
            Top             =   1110
            Width           =   180
         End
         Begin VB.Label lblRefDocDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่ พ.1-26"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   960
            TabIndex        =   16
            Top             =   1110
            Width           =   825
         End
         Begin VB.Label lblRefDocNo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "อ้างอิงใบ พ.1-26 เลขที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   2820
            TabIndex        =   11
            Top             =   750
            Width           =   1515
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "หน่วยงาน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1095
            TabIndex        =   9
            Top             =   390
            Width           =   690
         End
         Begin VB.Label lblBudgetYear 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ปีงบฯ ที่เงินเข้าคลัง"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   480
            TabIndex        =   6
            Top             =   750
            Width           =   1305
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   3525
         Left            =   60
         TabIndex        =   1
         Top             =   1935
         Width           =   8805
         _ExtentX        =   15531
         _ExtentY        =   6218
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
         FormatStyle(1)  =   "frmACCS219.frx":0000
         FormatStyle(2)  =   "frmACCS219.frx":015C
         FormatStyle(3)  =   "frmACCS219.frx":020C
         FormatStyle(4)  =   "frmACCS219.frx":02C0
         FormatStyle(5)  =   "frmACCS219.frx":0398
         FormatStyle(6)  =   "frmACCS219.frx":0450
         FormatStyle(7)  =   "frmACCS219.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS219.frx":0550
      End
   End
End
Attribute VB_Name = "frmACCS219"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "frmACCS219"
Private Const SCREEN_ID As String = "ACCS219"
Private Const TITLE_NAME As String = "ข้อมูลใบบันทึกหลักฐานข้อตกลงซื้อสิ่งของจากการขายทอดตลาด"
Private mLock As ClsLockUI

Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private mCOrg As clsOrg

Private Enum GCOL
   C_SEQ = 0
   C_DOC_DATE
   C_DOC_NO
   C_BIDDER_NAME
   C_TOTAL_PRICE
   C_SEND_BUDGET_YEAR
   C_P126_ID
   C_E13_P126_FLAG
   C_COUNT
End Enum

Private MainMode As Enum_ScrMode

Private mSelected As Boolean
Private mRefDocNo As String
Private mE13P126Flag As String

Private mBudgetYear As String
Private mDisposalType As String

Private mRevenueTypeId As String

Public Property Let P_REBENUETYPE_ID(sVal As String)
   mRevenueTypeId = sVal
End Property

Public Property Let P_BUDGET_YEAR(sBudgetYear As String)
   mBudgetYear = sBudgetYear
End Property

Public Property Let P_DISPOSAL_TYPE(sDisposalType As String)
   mDisposalType = sDisposalType
End Property

Public Property Get P_SELECTED() As Boolean
   P_SELECTED = mSelected
End Property

Public Property Get P_REF_DOC_NO() As String
   P_REF_DOC_NO = mRefDocNo
End Property

Public Property Get P_E13_P126_FLAG() As String
   P_E13_P126_FLAG = mE13P126Flag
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
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ พ.1-26", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ พ.1-26", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อผู้ซื้อ", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่นำส่ง", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบฯ ที่เงินเข้าคลัง", 4, jgexAlignCenter)
   
   m_TotalWidth = 22
   
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, GRID_ROW_HEADER_WIDTH)
   Call mCArray.Init(GCOL.C_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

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
Dim sServiceName As String
Dim RowCount As Long
Dim cls As clsPipeData
Dim i As Integer
Dim pData() As String

Dim sBudgetYear As String
Dim sOrgId As String
Dim sDocDateFr As String
Dim sDocDateTo As String
Dim sRefDocNo As String
Dim sBidderName As String
Dim sDisposalType As String
LoadData = False
cmdSelect.Enabled = False
   sBudgetYear = Trim$(txtBudgetyear.Text)
   sOrgId = gUser.ORG_ID
   sDocDateFr = DateDMY2YMD(mskDate(0).Text)
   sDocDateTo = DateDMY2YMD(mskDate(1).Text)
   sRefDocNo = txtRefDocNo.Text
   sBidderName = txtBidderName.Text
   
   Select Case mRevenueTypeId
      Case "3": sDisposalType = "E"
      Case "4": sDisposalType = "P"
      Case "8": sDisposalType = "E"
      Case "9": sDisposalType = "P"
      Case "19": sDisposalType = "C"
      Case "20": sDisposalType = "B"
      Case "24": sDisposalType = "S"
   End Select
   
   sServiceName = "A2_LstDisposal"
   
   mCArray.Clear
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", txtBudgetyear.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "WD_BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", sOrgId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DISPOSAL_TYPE", sDisposalType) Then GoTo BEFORE_EXIT
   
   If mskDate(0).Text <> gConstMskDate Then
      If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE_FROM", sDocDateFr) Then GoTo BEFORE_EXIT
   End If
   
   If mskDate(1).Text <> gConstMskDate Then
      If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE_TO", sDocDateTo) Then GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtRefDocNo.Text) <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "REF_DOC_NO", sRefDocNo) Then GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtBidderName.Text) <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "BIDDER_NAME", sBidderName) Then GoTo BEFORE_EXIT
   End If

   If Not CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   RowCount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))
   
   Set cls = New clsPipeData
   
   With cls
   
      Call .Init(gSaSc, ColumnPipe, RowCount, GCOL.C_COUNT, rcode)
      Call .SetValue(GCOL.C_P126_ID, "P126_ID")
      Call .SetValue(GCOL.C_DOC_DATE, "DOC_DATE")
      Call .SetValue(GCOL.C_DOC_NO, "DOC_NO")
      Call .SetValue(GCOL.C_BIDDER_NAME, "BIDDER_NAME")
      Call .SetValue(GCOL.C_TOTAL_PRICE, "TOTAL_PRICE")
      Call .SetValue(GCOL.C_E13_P126_FLAG, "E13_P126_FLAG")
      Call .SetValue(GCOL.C_SEND_BUDGET_YEAR, "SEND_BUDGET_YEAR")
      
      ReDim pData(GCOL.C_COUNT) As String
      
      For i = 0 To RowCount - 1
         pData(GCOL.C_SEQ) = i + 1
         pData(GCOL.C_P126_ID) = .GetValue(GCOL.C_P126_ID)
         pData(GCOL.C_DOC_DATE) = ThaiDate(.GetValue(GCOL.C_DOC_DATE))
         pData(GCOL.C_DOC_NO) = .GetValue(GCOL.C_DOC_NO)
         pData(GCOL.C_BIDDER_NAME) = .GetValue(GCOL.C_BIDDER_NAME)
         pData(GCOL.C_TOTAL_PRICE) = Format_Money(.GetValue(GCOL.C_TOTAL_PRICE))
         pData(GCOL.C_E13_P126_FLAG) = .GetValue(GCOL.C_E13_P126_FLAG)
         pData(GCOL.C_SEND_BUDGET_YEAR) = .GetValue(GCOL.C_SEND_BUDGET_YEAR)
         mCArray.Add pData
         
      Next i
   
   End With
   
   mCGridEx.Rebind
  cmdSelect.Enabled = True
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

Private Sub SetLocalMode(ScrMode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case ScrMode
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
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
ValidateData = False
   Dim errType As Enum_ErrorType
   
   If Trim$(txtBudgetyear.Text) <> "" Then
       If Not AccValidate_BudgetYear(txtBudgetyear.Text, , False) Then
            mLock.UnlockUI
            If txtBudgetyear.Visible And txtBudgetyear.Enabled Then
               txtBudgetyear.SetFocus
            End If
            GoTo BEFORE_EXIT
        End If
        
        If val(Trim$(txtBudgetyear.Text)) > val(mBudgetYear) Then
            MsgBox lblBudgetYear.Caption & " ต้องไม่มากกว่าปีงบประมาณที่ขอถอนคืน " & mBudgetYear, vbExclamation, MSG_TITLE_EXCLAMATION
            mLock.UnlockUI
            If txtBudgetyear.Visible And txtBudgetyear.Enabled Then
               txtBudgetyear.SetFocus
            End If
            GoTo BEFORE_EXIT
        End If
   End If
   
   If Not AccValidate_Date_FromTo(mskDate(0).Text, mskDate(1).Text, lblRefDocDate.Caption, " ถึง ", , , , errType) Then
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

Private Function InitCtrlProperty() As Boolean
On Error GoTo ErrHandle
Dim TabIndex As Integer

   Call SetSmartTextBoxProperty(txtOrgCode, TabIndex, True, , gMaxLenghtOrgCodeFormat)
   Call SetSmartTextBoxProperty(txtOrgName, TabIndex, True)
   
   Call SetSmartTextBoxProperty(txtBudgetyear, TabIndex, True, eNumberOnly, gMaxLengthBudgetYear)
   
   Call SetSmartTextBoxProperty(txtRefDocNo, TabIndex, , , 40)
   
   Call SetMskEdBoxProperty(mskDate(0), TabIndex, gConstMskDateFormat)
   Call SetCtrlProperty(cmdDate(0), TabIndex)
   
   Call SetMskEdBoxProperty(mskDate(1), TabIndex, gConstMskDateFormat)
   Call SetCtrlProperty(cmdDate(1), TabIndex)
   
   Call SetSmartTextBoxProperty(txtBidderName, TabIndex, , , gMaxLengthName)
   
   Call SetCtrlProperty(cmdSearch, TabIndex)
   Call SetCtrlProperty(cmdClear, TabIndex)
   
   Call SetCtrlProperty(grdData, TabIndex)
   
   Call SetCtrlProperty(cmdSelect, TabIndex)
   Call SetCtrlProperty(cmdExit, TabIndex)
      
   cmdSelect.Enabled = False
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCtrlProperty")
   err.Raise gErrhandler.LastErrNo, "InitCtrlProperty", gErrhandler.LastErrMsg
End Function

Private Sub ClearCondition()
On Error GoTo ErrHandle

   txtRefDocNo.Text = ""
   txtBudgetyear.Text = mBudgetYear
   
   mskDate(0).Text = gConstMskDate
   mskDate(1).Text = gConstMskDate
   
   txtBidderName.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearCondition")
   err.Raise gErrhandler.LastErrNo, "ClearCondition", gErrhandler.LastErrMsg
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   MainMode = Initial
   Call SetLocalMode(MainMode)
   Call ClearCondition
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

Private Sub SelectData()
On Error GoTo ErrHandle
   If grdData.row = 0 Or grdData.row = -1 Then GoTo BEFORE_EXIT
   
   mSelected = True
   mRefDocNo = mCArray(grdData.row, GCOL.C_DOC_NO)
   mE13P126Flag = mCArray(grdData.row, GCOL.C_E13_P126_FLAG)
   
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
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set mCArray = New CgrdArray
   Set mCGridEx = New CGridEX
      
   Me.Caption = TITLE_NAME & "[" & SCREEN_ID & "]"
   
   Call InitCtrlProperty
   Call initGrid
   
   MainMode = Initial
   Call SetLocalMode(MainMode)
   Call InitForm_Style(Me)
   txtOrgCode.Text = Format_OrgAddress(gUser.org_fullcode)
   txtOrgName.Text = gUser.org_name
   txtBudgetyear.Text = mBudgetYear
   cmdSelect.Enabled = False
   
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

   Set frmACCS219 = Nothing
   Set mLock = Nothing
   Set mCArray = Nothing
   Set mCGridEx = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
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

Private Sub ClearGrid()
On Error GoTo ErrHandle

   cmdSelect.Enabled = False
   If mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT

   mCArray.Clear
   mCGridEx.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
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

Private Sub txtBidderName_Change()
On Error GoTo ErrHandle
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBidderName_Change")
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

Private Sub txtRefDocNo_Change()
On Error GoTo ErrHandle
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRefDocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
