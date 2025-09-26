VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS306_5 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาข้อมูลเช็คค่าจ้าง [ACCS306_5]"
   ClientHeight    =   7185
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   9630
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7185
   ScaleWidth      =   9630
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   90
      TabIndex        =   18
      Top             =   6750
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   8220
      TabIndex        =   19
      Top             =   6720
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   6615
      Left            =   60
      TabIndex        =   20
      Top             =   30
      Width           =   9495
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   2295
         Left            =   30
         TabIndex        =   21
         Top             =   60
         Width           =   9450
         Begin EMS.SmartTextBox txtChequeNo 
            Height          =   315
            Index           =   1
            Left            =   3825
            TabIndex        =   4
            Top             =   660
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxLength       =   8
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
         Begin EMS.SmartTextBox txtChequeNo 
            Height          =   315
            Index           =   0
            Left            =   1770
            TabIndex        =   3
            Top             =   660
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxLength       =   8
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
         Begin VB.CommandButton cmdCalenReq 
            Height          =   315
            Index           =   3
            Left            =   5010
            Picture         =   "frmACCS306_5.frx":0000
            Style           =   1  'Graphical
            TabIndex        =   12
            Top             =   1440
            Width           =   375
         End
         Begin VB.CommandButton cmdCalenReq 
            Height          =   315
            Index           =   2
            Left            =   2970
            Picture         =   "frmACCS306_5.frx":0700
            Style           =   1  'Graphical
            TabIndex        =   10
            Top             =   1440
            Width           =   375
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Left            =   2550
            TabIndex        =   1
            TabStop         =   0   'False
            Top             =   285
            Width           =   375
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   285
            Left            =   7740
            TabIndex        =   15
            Top             =   255
            Width           =   1335
         End
         Begin VB.CommandButton cmdCalenReq 
            Height          =   315
            Index           =   1
            Left            =   5010
            Picture         =   "frmACCS306_5.frx":0E00
            Style           =   1  'Graphical
            TabIndex        =   8
            Top             =   1050
            Width           =   375
         End
         Begin VB.CommandButton cmdCalenReq 
            Height          =   315
            Index           =   0
            Left            =   2970
            Picture         =   "frmACCS306_5.frx":1500
            Style           =   1  'Graphical
            TabIndex        =   6
            Top             =   1050
            Width           =   375
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   285
            Left            =   7740
            TabIndex        =   16
            Top             =   600
            Width           =   1335
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   0
            Left            =   1785
            TabIndex        =   5
            Top             =   1050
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
            Left            =   3825
            TabIndex        =   7
            Top             =   1050
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Left            =   2970
            TabIndex        =   2
            TabStop         =   0   'False
            Top             =   285
            Width           =   4260
            _ExtentX        =   7514
            _ExtentY        =   556
            BackColor       =   14737632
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
         Begin MSMask.MaskEdBox mskOrg 
            Height          =   315
            Left            =   1785
            TabIndex        =   0
            Top             =   285
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            BackColor       =   16777215
            Enabled         =   0   'False
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   2
            Left            =   1785
            TabIndex        =   9
            Top             =   1440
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
            Index           =   3
            Left            =   3825
            TabIndex        =   11
            Top             =   1440
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtReqNo 
            Height          =   315
            Index           =   0
            Left            =   1785
            TabIndex        =   13
            Top             =   1830
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            MaxLength       =   10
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
         Begin EMS.SmartTextBox txtReqNo 
            Height          =   315
            Index           =   1
            Left            =   3825
            TabIndex        =   14
            Top             =   1830
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            MaxLength       =   10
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
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   3240
            TabIndex        =   30
            Top             =   690
            Width           =   420
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่เช็ค "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   180
            TabIndex        =   29
            Top             =   720
            Width           =   1515
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   3240
            TabIndex        =   28
            Top             =   1860
            Width           =   420
         End
         Begin VB.Label lblReqNo 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่ฎีกา "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   150
            TabIndex        =   27
            Top             =   1890
            Width           =   1515
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   3240
            TabIndex        =   26
            Top             =   1500
            Width           =   420
         End
         Begin VB.Label lblReqDate 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ขอเบิก"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   45
            TabIndex        =   25
            Top             =   1500
            Width           =   1620
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "หน่วยงาน"
            ForeColor       =   &H00FF0000&
            Height          =   330
            Left            =   945
            TabIndex        =   24
            Top             =   330
            Width           =   720
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   3255
            TabIndex        =   23
            Top             =   1110
            Width           =   420
         End
         Begin VB.Label lblPVDate 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่เช็ค"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   45
            TabIndex        =   22
            Top             =   1110
            Width           =   1650
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   4125
         Left            =   30
         TabIndex        =   17
         Top             =   2430
         Width           =   9450
         _ExtentX        =   16669
         _ExtentY        =   7276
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
         FormatStyle(1)  =   "frmACCS306_5.frx":1C00
         FormatStyle(2)  =   "frmACCS306_5.frx":1D5C
         FormatStyle(3)  =   "frmACCS306_5.frx":1E0C
         FormatStyle(4)  =   "frmACCS306_5.frx":1EC0
         FormatStyle(5)  =   "frmACCS306_5.frx":1F98
         FormatStyle(6)  =   "frmACCS306_5.frx":2050
         ImageCount      =   0
         PrinterProperties=   "frmACCS306_5.frx":2130
      End
   End
End
Attribute VB_Name = "frmACCS306_5"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS306_5"
Private Const SCREEN_ID = "ACCS306_5"
Private Const TITLE_NAME = "ค้นหาข้อมูลใบสำคัญจ่ายสำหรับจัดทำเช็ค"
Private CountAct As Long
Private Const CONST_REQ_REF_OPTION = 2
Private mClsOrg As clsOrg

Private Const C_IDX_PV_DATE_FROM As Integer = 0
Private Const C_IDX_PV_DATE_TO As Integer = 1
Private Const C_IDX_REQ_DATE_FROM As Integer = 2
Private Const C_IDX_REQ_DATE_TO As Integer = 3

Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Dim blnEOF As Boolean
Dim m_CANCEL As Boolean
Private mSelChequeId As String

Private mPVId As String
Private mPVNo As String
Private mBookBankId As String
Private mORG_ID As String
Private mReqDateFrom As String
Private mReqDateTo As String
Private mPvDateFrom As String
Private mPvDateTo As String
Private mTotalPaidAmt As String
Private mRemainAmt As String
Private mChequeID As String
Private mChequeDate As String
Private mChequeNo As String
Private mReqNo As String
Private mChequeAmt As String
Private mBudgetYear As String

Private sCode As String

Private Enum COL
   CHEQUE_ID = 0
   CHEQUE_NO
   CHEQUE_DATE
   PAYEE
   REQ_NO
   REQ_DATE
   CHEQUE_AMT
   PV_ID
   PV_NO
   PV_DATE
   TOTAL_DOC_AMT
   TOTAL_PAID_AMT
   BOOK_BANK_ID
   REMAIN_AMT
   BUDGET_YEAR
   count
End Enum

Public Property Get PVId() As String
   PVId = mPVId
End Property

Public Property Get PVNo() As String
   PVNo = mPVNo
End Property

Public Property Get totalPaidAmt() As String
   totalPaidAmt = mTotalPaidAmt
End Property

Public Property Get remainAmt() As String
   remainAmt = mRemainAmt
End Property

Public Property Get BookBankId() As String
   BookBankId = mBookBankId
End Property

Public Property Get ChequeId() As String
   ChequeId = mChequeID
End Property

Public Property Get ChequeDate() As String
   ChequeDate = mChequeDate
End Property

Public Property Get ChequeNo() As String
   ChequeNo = mChequeNo
End Property

Public Property Get ReqNo() As String
   ReqNo = mReqNo
End Property

Public Property Get ChequeAmt() As String
   ChequeAmt = mChequeAmt
End Property

Public Property Get budgetYear() As String
   budgetYear = mBudgetYear
End Property

Public Property Get SelectCancel() As Boolean
   SelectCancel = m_CANCEL
End Property

Public Property Let SelChequeId(val As String)
   mSelChequeId = val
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

Private Sub cmdFind_Click()
      Set mClsOrg = New clsOrg
      Call OnCmdOrgClick(mskOrg, txtOrgName, mClsOrg)
      mORG_ID = mClsOrg.ORG_ID
End Sub

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle

   If mCArray.ItemCount > 0 Then
      mPVId = mCArray(grdData.row, COL.PV_ID)
      mPVNo = mCArray(grdData.row, COL.PV_NO)
      mTotalPaidAmt = mCArray(grdData.row, COL.TOTAL_PAID_AMT)
      mBookBankId = mCArray(grdData.row, COL.BOOK_BANK_ID)
      mRemainAmt = mCArray(grdData.row, COL.REMAIN_AMT)
      mChequeID = mCArray(grdData.row, COL.CHEQUE_ID)
      mChequeNo = mCArray(grdData.row, COL.CHEQUE_NO)
      mChequeDate = mCArray(grdData.row, COL.CHEQUE_DATE)
      mReqNo = mCArray(grdData.row, COL.REQ_NO)
      mChequeAmt = mCArray(grdData.row, COL.CHEQUE_AMT)
      mBudgetYear = mCArray(grdData.row, COL.BUDGET_YEAR)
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

   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   mORG_ID = gUser.ORG_ID
   Me.tag = SCREEN_ID
    
   Call InitForm_Style(Me, True, True)
   Call initGrid

   For i = 0 To 3
      cmdCalenReq(i).Picture = LoadResPicture("CALENDAR", 0)
   Next i
   
   m_CANCEL = True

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

   If mCArray.ItemCount > 0 And mChequeID <> "" Then
      m_CANCEL = False
   Else
      m_CANCEL = True
   End If

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray

   m_TotalWidth = 19

   Call Grid_Init_Default(grdData, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสอ้างอิงเช็ค", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เช็ค", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เช็ค", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สั่งจ่าย", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ฎีกา", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ขอเบิก", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 3, jgexAlignRight)
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   Call mCArray.Init(COL.count)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   
   mskOrg.Text = Format_Org(gUser.ORG_FULLCODE, True)
   txtOrgName.Text = gUser.ORG_NAME
   mskOrg.Enabled = False
   cmdFind.Enabled = False
   cmdSelect.Enabled = False
   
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
Dim rowCount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim pCode As String
Dim pMsg As String
Dim cls As clsPipeData

   LoadData = False
   If mCArray.ItemCount > 0 Then: mCArray.Clear

   'Validate
   If Not ValidateData Then GoTo BEFORE_EXIT
   'get data
  
   If Len(Trim$(txtChequeNo(0).Text)) > 0 And Len(Trim$(txtChequeNo(1).Text)) = 0 Then
      txtChequeNo(1).Text = txtChequeNo(0).Text
   End If
  
   mReqDateFrom = DateDMY2YMD(mskDate(C_IDX_REQ_DATE_FROM).Text)
   mReqDateTo = DateDMY2YMD(mskDate(C_IDX_REQ_DATE_TO).Text)
   If Len(mReqDateTo) = 0 And Len(mReqDateFrom) > 0 Then
      mReqDateTo = mReqDateFrom
      mskDate(C_IDX_REQ_DATE_TO).Text = mskDate(C_IDX_REQ_DATE_FROM).Text
   End If
   mPvDateFrom = DateDMY2YMD(mskDate(C_IDX_PV_DATE_FROM).Text)
   mPvDateTo = DateDMY2YMD(mskDate(C_IDX_PV_DATE_TO).Text)
   If Len(mPvDateTo) = 0 And Len(mPvDateFrom) > 0 Then
      mPvDateTo = mPvDateFrom
      mskDate(C_IDX_PV_DATE_TO).Text = mskDate(C_IDX_PV_DATE_FROM).Text
   End If
   If Len(Trim$(txtReqNo(0).Text)) > 0 And Len(Trim$(txtReqNo(1).Text)) = 0 Then
      txtReqNo(1).Text = txtReqNo(0).Text
   End If
   
'
'
'   mREQ_REF = CONST_REQ_REF_OPTION
'   mDOC_NO = txtDocNo.Text
'   mFROM_DOC_DATE = DateDMY2YMD(mskDate(0).Text)
'   mTO_DOC_DATE = DateDMY2YMD(mskDate(1).Text)
'   mFROM_DOC_AMT = txtAmtFrom(4).Text
'   mTO_DOC_AMT = txtAmtTo(5).Text
'   mREQ_NAME = txtPayto.Text

   pSASD = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mORG_ID) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CHEQUE_DATE_FROM", mPvDateFrom) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CHEQUE_DATE_TO", mPvDateTo) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REQ_DATE_FROM", mReqDateFrom) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REQ_DATE_TO", mReqDateTo) Then: GoTo BEFORE_EXIT
'   If Not SASDAddVar(gSaSc, pSASD, "PV_NO", txtPVNo.Text) Then: GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "REQ_NO_FROM", txtReqNo(0).Text) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REQ_NO_TO", txtReqNo(1).Text) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CHEQUE_NO_FROM", txtChequeNo(0).Text) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CHEQUE_NO_TO", txtChequeNo(1).Text) Then: GoTo BEFORE_EXIT
   
   'กรณีรวมเช็ค
    If mSelChequeId <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "SELECT_LIST", mSelChequeId) Then: GoTo BEFORE_EXIT
    End If
   
   If Not CallService(gSaSc, "A3_SrhPVForCheque", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then: GoTo BEFORE_EXIT
   
   rowCount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))
  
   Set cls = New clsPipeData
   
   If Not cls.Init(gSaSc, ColumnPipe, rowCount, COL.count, rcode) Then GoTo BEFORE_EXIT
      
   ReDim pData(COL.count - 1) As String
   
'   ReDim out_REF_ID(Rowcount) As String
'   ReDim out_doc_date(Rowcount) As String
'   ReDim out_Doc_no(Rowcount) As String
'   ReDim out_VL_ID(Rowcount) As String
'   ReDim out_REF_TYPE(Rowcount) As Integer
   
   Call cls.SetValue(COL.CHEQUE_ID, "CHEQUE_ID")
   Call cls.SetValue(COL.CHEQUE_NO, "CHEQUE_NO")
   Call cls.SetValue(COL.CHEQUE_DATE, "CHEQUE_DATE")
   Call cls.SetValue(COL.PAYEE, "PAYEE")
   Call cls.SetValue(COL.REQ_NO, "REQ_NO")
   Call cls.SetValue(COL.REQ_DATE, "REQ_DATE")
   Call cls.SetValue(COL.CHEQUE_AMT, "CHEQUE_AMT")
   Call cls.SetValue(COL.PV_ID, "PV_ID")
   Call cls.SetValue(COL.PV_NO, "PV_NO")
   Call cls.SetValue(COL.PV_DATE, "PV_DATE")
   Call cls.SetValue(COL.TOTAL_DOC_AMT, "TOTAL_DOC_AMT")
   Call cls.SetValue(COL.TOTAL_PAID_AMT, "TOTAL_PAID_AMT")
   Call cls.SetValue(COL.BOOK_BANK_ID, "BOOK_BANK_ID")
   Call cls.SetValue(COL.REMAIN_AMT, "REMAIN_AMT")
   Call cls.SetValue(COL.BUDGET_YEAR, "BUDGET_YEAR")

   For i = 0 To rowCount - 1
      pData(COL.CHEQUE_ID) = cls.GetValue(COL.CHEQUE_ID)
      pData(COL.CHEQUE_NO) = cls.GetValue(COL.CHEQUE_NO)
      pData(COL.CHEQUE_DATE) = ThaiDate(cls.GetValue(COL.CHEQUE_DATE))
      pData(COL.PAYEE) = cls.GetValue(COL.PAYEE)
      pData(COL.REQ_NO) = cls.GetValue(COL.REQ_NO)
      pData(COL.REQ_DATE) = ThaiDate(cls.GetValue(COL.REQ_DATE))
      pData(COL.CHEQUE_AMT) = Format_Money(cls.GetValue(COL.CHEQUE_AMT))
      pData(COL.PV_ID) = cls.GetValue(COL.PV_ID)
      pData(COL.PV_NO) = cls.GetValue(COL.PV_NO)
      pData(COL.PV_DATE) = ThaiDate(cls.GetValue(COL.PV_DATE))
      pData(COL.TOTAL_DOC_AMT) = Format_Money(cls.GetValue(COL.TOTAL_DOC_AMT))
      pData(COL.TOTAL_PAID_AMT) = Format_Money(cls.GetValue(COL.TOTAL_PAID_AMT))
      pData(COL.BOOK_BANK_ID) = cls.GetValue(COL.BOOK_BANK_ID)
      pData(COL.REMAIN_AMT) = Format_Money(cls.GetValue(COL.REMAIN_AMT))
      pData(COL.BUDGET_YEAR) = cls.GetValue(COL.BUDGET_YEAR)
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
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEx = Nothing
   Set mCArray = Nothing
   Set frmACCS306_5 = Nothing
   mSelChequeId = ""
   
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
   
   If grdData.row > 0 And mCArray.ItemCount > 0 Then
      mPVId = mCArray(grdData.row, COL.PV_ID)
      mPVNo = mCArray(grdData.row, COL.PV_NO)
      mTotalPaidAmt = mCArray(grdData.row, COL.TOTAL_PAID_AMT)
      mBookBankId = mCArray(grdData.row, COL.BOOK_BANK_ID)
      mRemainAmt = mCArray(grdData.row, COL.REMAIN_AMT)
      mChequeID = mCArray(grdData.row, COL.CHEQUE_ID)
      mChequeNo = mCArray(grdData.row, COL.CHEQUE_NO)
      mChequeDate = mCArray(grdData.row, COL.CHEQUE_DATE)
      mReqNo = mCArray(grdData.row, COL.REQ_NO)
      mChequeAmt = mCArray(grdData.row, COL.CHEQUE_AMT)
      mBudgetYear = mCArray(grdData.row, COL.BUDGET_YEAR)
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

            
   For Each obj In Me
       If (TypeOf obj Is SmartTextBox) Then
          If Not obj Is txtOrgName Then obj.Text = ""
       End If
       If (TypeOf obj Is MaskEdBox) Then
          If Not obj Is mskOrg Then obj.Text = ClearMskEd(obj)
       End If
   Next obj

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
   Dim sOrgName As String
   Dim enErrType As Enum_ErrorType

   ValidateData = False
   sCode = ""
   
   If Trim$(mskOrg.Text) = gConstOrgFormat Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblOrg.Caption, "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If mskOrg.Visible And mskOrg.Enabled Then mskOrg.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not Trim$(mskOrg.Text) = gConstOrgFormat Then
      If GetOrg_Acc(mClsOrg, mskOrg) Then
         txtOrgName.Text = mClsOrg.ORG_NAME
         mskOrg.Text = mClsOrg.ORG_FULLCODE
      Else
         GoTo BEFORE_EXIT
      End If
   End If
   
'   If Not AccValidate_Date_FromTo_Ex(mskDate(C_IDX_PV_DATE_FROM), mskDate(C_IDX_PV_DATE_TO), lblPVDate.Caption & "(จาก)", lblPVDate.Caption & "(ถึง)") Then
'      mLock.UnlockUI
'      If mskDate(C_IDX_PV_DATE_FROM).Enabled Then: mskDate(C_IDX_PV_DATE_FROM).SetFocus
'      GoTo BEFORE_EXIT
'   End If
   
'   If Not AccValidate_Lengh(txtPVNo.Text, lblPvNo.Caption, 0, 20) Then
'      mLock.UnlockUI
'      If txtPVNo.Enabled Then: txtPVNo.SetFocus
'      GoTo BEFORE_EXIT
'   End If
   
   If Not AccValidate_Date_FromTo_Ex(mskDate(C_IDX_PV_DATE_FROM), mskDate(C_IDX_PV_DATE_TO), lblPVDate.Caption & "(จาก)", lblPVDate.Caption & "(ถึง)", enErrType) Then
      
      mLock.UnlockUI
      Select Case enErrType
         Case ERR_TYPE_FROM
            If mskDate(C_IDX_PV_DATE_FROM).Enabled And mskDate(C_IDX_PV_DATE_FROM).Visible Then
               mskDate(C_IDX_PV_DATE_FROM).SetFocus
            End If
         Case ERR_TYPE_TO
            If mskDate(C_IDX_PV_DATE_TO).Enabled And mskDate(C_IDX_PV_DATE_TO).Visible Then
               mskDate(C_IDX_PV_DATE_TO).SetFocus
            End If
      End Select
      GoTo BEFORE_EXIT
   End If

   
   If Not AccValidate_Date_FromTo_Ex(mskDate(C_IDX_REQ_DATE_FROM), mskDate(C_IDX_REQ_DATE_TO), lblReqDate.Caption & "(จาก)", lblReqDate.Caption & "(ถึง)", enErrType) Then
      
      mLock.UnlockUI
      Select Case enErrType
         Case ERR_TYPE_FROM
            If mskDate(C_IDX_REQ_DATE_FROM).Enabled And mskDate(C_IDX_REQ_DATE_FROM).Visible Then
               mskDate(C_IDX_REQ_DATE_FROM).SetFocus
            End If
         Case ERR_TYPE_TO
            If mskDate(C_IDX_REQ_DATE_TO).Enabled And mskDate(C_IDX_REQ_DATE_TO).Visible Then
               mskDate(C_IDX_REQ_DATE_TO).SetFocus
            End If
      End Select
      GoTo BEFORE_EXIT
   End If

   If Not AccValidate_String_FromTo(txtReqNo(0).Text, txtReqNo(1).Text, lblReqNo.Caption & "(จาก)", lblReqNo.Caption & "(ถึง)", False) Then
      mLock.UnlockUI
      If txtReqNo(0).Enabled Then: txtReqNo(0).SetFocus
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

   If Not mPVId = "" Then mPVId = ""
   If Not mPVNo = "" Then mPVNo = ""
   If Not mTotalPaidAmt = "" Then mTotalPaidAmt = ""
   If Not mPvDateFrom = "" Then mPvDateFrom = ""
   If Not mPvDateTo = "" Then mPvDateTo = ""
   If Not mReqDateFrom = "" Then mReqDateFrom = ""
   If Not mReqDateTo = "" Then mReqDateTo = ""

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

Private Sub mskOrg_Change()
On Error GoTo ErrHandle
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_GotFocus()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SetHighLightMaskEdBox(mskOrg)

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_KeyDown(KeyCode As Integer, Shift As Integer)
 On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim clsOrg As clsOrg
   
   Set clsOrg = New clsOrg
   
   If KeyCode = 13 Then
      If mskOrg.Text = gConstOrgFormat Then
         GoTo BEFORE_EXIT
      End If
      
      If Not Validate_Org(mskOrg, , lblOrg.Caption) Then mLock.UnlockUI: mskOrg.SetFocus: GoTo BEFORE_EXIT
      If Not GetOrg_Acc(clsOrg, mskOrg) Then Call ClearData: GoTo BEFORE_EXIT
      mskOrg.Text = clsOrg.ORG_FULLCODE
      txtOrgName.Text = clsOrg.ORG_NAME
      
   Else
      
   Call ClearGrid
   txtOrgName.Text = ""
         
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_KeyDown")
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

Private Sub txtAmtFrom_Change(Index As Integer)
On Error GoTo ErrHandle
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAmtFrom_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAmtTo_Change(Index As Integer)
On Error GoTo ErrHandle
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAmtTo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo_Change()
On Error GoTo ErrHandle
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPayto_Change()
On Error GoTo ErrHandle
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPayto_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtChequeNo_Change(Index As Integer)
   On Error GoTo ErrHandle
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtChequeNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtReqNo_Change(Index As Integer)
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

