VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS302_2 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาข้อมูลใบสำคัญจ่าย [ACCS302_2]"
   ClientHeight    =   7080
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   9660
   ForeColor       =   &H00000000&
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7080
   ScaleWidth      =   9660
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   6615
      Left            =   60
      TabIndex        =   16
      Top             =   0
      Width           =   9495
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   2235
         Left            =   30
         TabIndex        =   17
         Top             =   120
         Width           =   9450
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   285
            Left            =   7740
            TabIndex        =   12
            Top             =   600
            Width           =   1335
         End
         Begin VB.CommandButton cmdCalen 
            Height          =   315
            Left            =   2970
            Picture         =   "frmACCS302_2.frx":0000
            Style           =   1  'Graphical
            TabIndex        =   5
            TabStop         =   0   'False
            Top             =   1050
            Width           =   375
         End
         Begin VB.CommandButton cmdCalenTo 
            Height          =   315
            Left            =   5010
            Picture         =   "frmACCS302_2.frx":0700
            Style           =   1  'Graphical
            TabIndex        =   7
            TabStop         =   0   'False
            Top             =   1050
            Width           =   375
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   285
            Left            =   7740
            TabIndex        =   11
            Top             =   255
            Width           =   1335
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
         Begin EMS.SmartTextBox txtDocNo 
            Height          =   315
            Left            =   1785
            TabIndex        =   3
            Top             =   660
            Width           =   3615
            _ExtentX        =   6376
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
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
            Left            =   1785
            TabIndex        =   4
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
            TabIndex        =   6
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
         Begin EMS.SmartTextBox txtAmtFrom 
            Height          =   315
            Index           =   4
            Left            =   1785
            TabIndex        =   9
            Top             =   1800
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            InputStyle      =   2
            MaxLength       =   16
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
         Begin EMS.SmartTextBox txtAmtTo 
            Height          =   315
            Index           =   5
            Left            =   3825
            TabIndex        =   10
            Top             =   1800
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            InputStyle      =   2
            MaxLength       =   16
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
         Begin EMS.SmartTextBox txtPayto 
            Height          =   315
            Left            =   1785
            TabIndex        =   8
            Top             =   1425
            Width           =   5430
            _ExtentX        =   9578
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
         Begin VB.Label lblAmtTo 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3390
            TabIndex        =   24
            Top             =   1860
            Width           =   285
         End
         Begin VB.Label lblAmt 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "จำนวนเงิน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   900
            TabIndex        =   23
            Top             =   1860
            Width           =   765
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ใบสำคัญจ่าย"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   45
            TabIndex        =   22
            Top             =   1110
            Width           =   1620
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   3255
            TabIndex        =   21
            Top             =   1110
            Width           =   420
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่ใบสำคัญจ่าย "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   150
            TabIndex        =   20
            Top             =   720
            Width           =   1515
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "หน่วยงาน"
            ForeColor       =   &H00FF0000&
            Height          =   330
            Left            =   945
            TabIndex        =   19
            Top             =   330
            Width           =   720
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "จ่ายให้"
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   945
            TabIndex        =   18
            Top             =   1470
            Width           =   720
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   4125
         Left            =   30
         TabIndex        =   13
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
         FormatStyle(1)  =   "frmACCS302_2.frx":0E00
         FormatStyle(2)  =   "frmACCS302_2.frx":0F5C
         FormatStyle(3)  =   "frmACCS302_2.frx":100C
         FormatStyle(4)  =   "frmACCS302_2.frx":10C0
         FormatStyle(5)  =   "frmACCS302_2.frx":1198
         FormatStyle(6)  =   "frmACCS302_2.frx":1250
         ImageCount      =   0
         PrinterProperties=   "frmACCS302_2.frx":1330
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   8220
      TabIndex        =   15
      Top             =   6660
      Width           =   1335
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   90
      TabIndex        =   14
      Top             =   6690
      Width           =   1335
   End
End
Attribute VB_Name = "frmACCS302_2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS302_2"
Private Const SCREEN_ID = "ACCS302_2"
Private Const TITLE_NAME = "ค้นหาข้อมูลใบสำคัญจ่าย"
Private CountAct As Long
Private Const CONST_REQ_REF_OPTION = 2
Private mClsOrg As clsOrg

Private Enum COL
   C_VL_ID = 0
   C_REF_TYPE
   C_REF_ID
   C_DOC_DATE
   C_DOC_NO
   C_REQ_NAME
   C_REQ_AMT
   C_PAY_PERIOD_NO
   C_DEBIT_REQ_TYPE
   C_COUNT
End Enum

Private Enum GridLine
   ln1 = 0
   ln2
   ln3
   ln4
End Enum

Private mREQ_REF As String
Private mORG_ID As String
Private mDOC_NO As String
Private mFROM_DOC_DATE As String
Private mTO_DOC_DATE As String
Private mSUPPLIER_ID As String
Private mREQ_NAME As String
Private mFROM_DOC_AMT As String
Private mTO_DOC_AMT As String

Private out_C_VL_ID() As String
Private out_C_REF_TYPE() As Integer
Private out_C_REF_ID() As String
Private out_C_DOC_DATE() As String
Private out_C_DOC_NO() As String
Private out_C_REQ_NAME() As String
Private out_C_REQ_AMT() As String
Private out_C_PAY_PERIOD_NO() As String
Private out_C_DEBIT_REQ_TYPE() As String

Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private engine As String
Dim blnEOF As Boolean
Dim m_CANCEL As Boolean
Private sCode As String
Private InputDate As String
Private RefId As String
Private docNo As String
Private VlId As String
Private RefType As Integer
Private mPayPeriodNo As String
Private mDebitReqType As String

Public Property Get gVlId() As String
   gVlId = VlId
End Property

Public Property Get gRefId() As String
   gRefId = RefId
End Property

Public Property Get gDocNo() As String
   gDocNo = docNo
End Property

Public Property Get gDocDate() As String
   gDocDate = InputDate
End Property

Public Property Get gRefType() As Integer
   gRefType = RefType
End Property

Public Property Get gPayPeriodNo() As String
   gPayPeriodNo = mPayPeriodNo
End Property

Public Property Get gDebitReqType() As String
   gDebitReqType = mDebitReqType
End Property

Public Property Get SelectCancel() As Boolean
      SelectCancel = m_CANCEL
End Property

Private Sub GetGridData()
On Error GoTo ErrHandle

   If mCArray.ItemCount > 0 Then
      docNo = out_C_DOC_NO(grdData.Row - 1)
      RefId = out_C_REF_ID(grdData.Row - 1)
      RefType = out_C_REF_TYPE(grdData.Row - 1)
      VlId = out_C_VL_ID(grdData.Row - 1)
      mPayPeriodNo = out_C_PAY_PERIOD_NO(grdData.Row - 1)
      mDebitReqType = out_C_DEBIT_REQ_TYPE(grdData.Row - 1)
      InputDate = out_C_DOC_DATE(grdData.Row - 1)
      m_CANCEL = False
      Call DoExit
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetGridData")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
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

   Call GetGridData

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
   Call InitGrid

   cmdCalen.Picture = LoadResPicture("CALENDAR", 0)
   cmdCalenTo.Picture = LoadResPicture("CALENDAR", 0)
   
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

Private Sub cmdCalen_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClickCalendar(mskDate(0))
   If Not mLock Is Nothing Then mLock.UnlockUI
   If mskDate(0).Enabled Then mskDate(0).SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCalen_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCalento_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClickCalendar(mskDate(1))
   If Not mLock Is Nothing Then mLock.UnlockUI
   If mskDate(1).Enabled Then mskDate(1).SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCalenTo_Click")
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
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray
m_TotalWidth = 19
   Call Grid_Init_Default(grdData, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบสำคัญจ่าย", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จ่ายให้", 9, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 3, jgexAlignRight)
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   Call mCArray.Init(GridLine.ln4 + 1)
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
  
   mREQ_REF = CONST_REQ_REF_OPTION
   mDOC_NO = txtDocNo.Text
   mFROM_DOC_DATE = DateDMY2YMD(mskDate(0).Text)
   mTO_DOC_DATE = DateDMY2YMD(mskDate(1).Text)
   mFROM_DOC_AMT = txtAmtFrom(4).Text
   mTO_DOC_AMT = txtAmtTo(5).Text
   mREQ_NAME = txtPayto.Text

   pSASD = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "REQ_REF", mREQ_REF) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mORG_ID) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", mDOC_NO) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FROM_DOC_DATE", mFROM_DOC_DATE) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TO_DOC_DATE", mTO_DOC_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SUPPLIER_ID", mSUPPLIER_ID) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REQ_NAME", mREQ_NAME) Then: GoTo BEFORE_EXIT
   If UnFormat_Number(mFROM_DOC_AMT) <> "0.00" Then
      If Not SASDAddVar(gSaSc, pSASD, "FROM_DOC_AMT", UnFormat_Number(mFROM_DOC_AMT)) Then: GoTo BEFORE_EXIT
   End If
   If UnFormat_Number(mTO_DOC_AMT) <> "0.00" Then
      If Not SASDAddVar(gSaSc, pSASD, "TO_DOC_AMT", UnFormat_Number(mTO_DOC_AMT)) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, pSASD, "VL_DOC_STATUS", "N") Then: GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "A3_LstForRequest", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then: GoTo BEFORE_EXIT
   
   rowCount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))
  
   Set cls = New clsPipeData
   
   If Not cls.Init(gSaSc, ColumnPipe, rowCount, COL.C_COUNT, rcode) Then GoTo BEFORE_EXIT
      
   ReDim pData(COL.C_COUNT - 1) As String
   
   ReDim out_C_REF_ID(rowCount) As String
   ReDim out_C_DOC_DATE(rowCount) As String
   ReDim out_C_DOC_NO(rowCount) As String
   ReDim out_C_VL_ID(rowCount) As String
   ReDim out_C_REF_TYPE(rowCount) As Integer
   ReDim out_C_PAY_PERIOD_NO(rowCount) As String
   ReDim out_C_DEBIT_REQ_TYPE(rowCount) As String
   
   Call cls.SetValue(COL.C_VL_ID, "VL_ID")
   Call cls.SetValue(COL.C_REF_TYPE, "REF_TYPE")
   Call cls.SetValue(COL.C_REF_ID, "REF_ID")
   Call cls.SetValue(COL.C_DOC_DATE, "DOC_DATE")
   Call cls.SetValue(COL.C_DOC_NO, "DOC_NO")
   Call cls.SetValue(COL.C_REQ_NAME, "REQ_NAME")
   Call cls.SetValue(COL.C_REQ_AMT, "REQ_AMT")
   Call cls.SetValue(COL.C_PAY_PERIOD_NO, "PAY_PERIOD_NO")
   Call cls.SetValue(COL.C_DEBIT_REQ_TYPE, "DEBIT_REQ_TYPE")

   For i = 0 To rowCount - 1
      out_C_DOC_DATE(i) = cls.GetValue(COL.C_DOC_DATE)
      out_C_VL_ID(i) = cls.GetValue(COL.C_VL_ID)
      out_C_REF_ID(i) = cls.GetValue(COL.C_REF_ID)
      out_C_DOC_NO(i) = cls.GetValue(COL.C_DOC_NO)
      out_C_REF_TYPE(i) = val(cls.GetValue(COL.C_REF_TYPE))
      out_C_PAY_PERIOD_NO(i) = cls.GetValue(COL.C_PAY_PERIOD_NO)
      out_C_DEBIT_REQ_TYPE(i) = cls.GetValue(COL.C_DEBIT_REQ_TYPE)
      
      pData(GridLine.ln1) = ThaiDate(out_C_DOC_DATE(i))
      pData(GridLine.ln2) = out_C_DOC_NO(i)
      pData(GridLine.ln3) = cls.GetValue(COL.C_REQ_NAME)
      pData(GridLine.ln4) = Format_Number(cls.GetValue(COL.C_REQ_AMT))
      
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
   Set frmACCS302_2 = Nothing
   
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
   
   Call GetGridData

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
   
   If Len(Trim$(txtDocNo.Text)) > 20 Then
      Call GetResMsg(0, GetMsg(Invalid_Data), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtDocNo.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not AccValidate_Date_FromTo_Ex(mskDate(0), mskDate(1), "วันที่เช็ค(จาก)", "วันที่เช็ค(ถึง)") Then
      mLock.UnlockUI
      If mskDate(0).Enabled Then: mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(UnFormat_Number(txtAmtFrom(4).Text))) > 16 Then
      Call GetResMsg(0, GetMsg(Invalid_Data), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtAmtFrom(4).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(UnFormat_Number(txtAmtTo(5).Text))) > 16 Then
      Call GetResMsg(0, GetMsg(Invalid_Data), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtAmtTo(5).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If UnFormat_Number(txtAmtFrom(4).Text) <> UnFormat_Number(0) And UnFormat_Number(txtAmtTo(5).Text) = UnFormat_Number(0) Then
      txtAmtTo(5).Text = txtAmtFrom(4).Text
   End If
   
   If Not AccValidate_Number_FromTo(UnFormat_Number(txtAmtFrom(4).Text), UnFormat_Number(txtAmtTo(5).Text), lblAmt.Caption, lblAmtTo.Caption) Then
      mLock.UnlockUI
      txtAmtFrom(4).SetFocus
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

   If Not mREQ_REF = "" Then mREQ_REF = ""
   If Not mDOC_NO = "" Then mDOC_NO = ""
   If Not mFROM_DOC_DATE = "" Then mFROM_DOC_DATE = ""
   If Not mTO_DOC_DATE = "" Then mTO_DOC_DATE = ""
   If Not mSUPPLIER_ID = "" Then mSUPPLIER_ID = ""
   If Not mREQ_NAME = "" Then mREQ_NAME = ""
   If Not mFROM_DOC_AMT = "" Then mFROM_DOC_AMT = ""
   If Not mTO_DOC_AMT = "" Then mTO_DOC_AMT = ""
   
End Sub

Private Sub mskDate_Change(index As Integer)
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

Private Sub mskDate_GotFocus(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SetHighLightMaskEdBox(mskDate(index))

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

Private Sub txtAmtFrom_Change(index As Integer)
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

Private Sub txtAmtTo_Change(index As Integer)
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
