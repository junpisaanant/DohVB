VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS302_1 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาข้อมูลใบสั่งซื้อ/ใบสั่งจ้าง (พ.1-28) [ACCS302_1]"
   ClientHeight    =   7110
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   9435
   ForeColor       =   &H00FF0000&
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7110
   ScaleWidth      =   9435
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   150
      TabIndex        =   16
      Top             =   6660
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   7980
      TabIndex        =   17
      Top             =   6660
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   6615
      Left            =   90
      TabIndex        =   18
      Top             =   0
      Width           =   9225
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   2235
         Left            =   0
         TabIndex        =   19
         Top             =   60
         Width           =   9225
         Begin VB.CommandButton cmdFindSupplier 
            Caption         =   "..."
            Height          =   315
            Left            =   2535
            TabIndex        =   9
            Top             =   1425
            Width           =   375
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Left            =   2550
            TabIndex        =   1
            Top             =   285
            Width           =   375
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   7740
            TabIndex        =   13
            Top             =   270
            Width           =   1335
         End
         Begin VB.CommandButton cmdCalenTo 
            Height          =   315
            Left            =   5010
            Picture         =   "frmACCS302_1.frx":0000
            Style           =   1  'Graphical
            TabIndex        =   7
            Top             =   1050
            Width           =   375
         End
         Begin VB.CommandButton cmdCalen 
            Height          =   315
            Left            =   2970
            Picture         =   "frmACCS302_1.frx":0700
            Style           =   1  'Graphical
            TabIndex        =   5
            Top             =   1050
            Width           =   375
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   7740
            TabIndex        =   14
            Top             =   720
            Width           =   1335
         End
         Begin EMS.SmartTextBox txtDocNo 
            Height          =   315
            Left            =   1785
            TabIndex        =   3
            Top             =   660
            Width           =   3615
            _extentx        =   6376
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disablebackcolor=   16777215
            disableforecolor=   0
            maxlength       =   20
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS302_1.frx":0E00
            textfont        =   "frmACCS302_1.frx":0E2C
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
            _extentx        =   7514
            _extenty        =   556
            backcolor       =   14737632
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0
            maxlength       =   0
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS302_1.frx":0E58
            textfont        =   "frmACCS302_1.frx":0E84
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
            ForeColor       =   0
            Enabled         =   0   'False
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtAmtFrom 
            Height          =   315
            Left            =   1785
            TabIndex        =   11
            Top             =   1800
            Width           =   1575
            _extentx        =   2778
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disablebackcolor=   16777215
            disableforecolor=   0
            inputstyle      =   2
            maxlength       =   16
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS302_1.frx":0EB0
            textfont        =   "frmACCS302_1.frx":0EDC
            alignment       =   1
            alignment       =   1
         End
         Begin EMS.SmartTextBox txtAmtTo 
            Height          =   315
            Left            =   3825
            TabIndex        =   12
            Top             =   1800
            Width           =   1575
            _extentx        =   2778
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disablebackcolor=   16777215
            disableforecolor=   0
            inputstyle      =   2
            maxlength       =   16
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS302_1.frx":0F08
            textfont        =   "frmACCS302_1.frx":0F34
            alignment       =   1
            alignment       =   1
         End
         Begin EMS.SmartTextBox txtCusName 
            Height          =   315
            Left            =   2955
            TabIndex        =   10
            Top             =   1425
            Width           =   4260
            _extentx        =   7514
            _extenty        =   556
            backcolor       =   14737632
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            maxlength       =   0
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS302_1.frx":0F60
            textfont        =   "frmACCS302_1.frx":0F8C
         End
         Begin EMS.SmartTextBox txtSupplierId 
            Height          =   315
            Left            =   1785
            TabIndex        =   8
            Top             =   1425
            Width           =   720
            _extentx        =   1270
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            maxlength       =   0
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS302_1.frx":0FB8
            textfont        =   "frmACCS302_1.frx":0FE4
         End
         Begin VB.Label lblSupplier 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ขาย"
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   945
            TabIndex        =   26
            Top             =   1470
            Width           =   720
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "หน่วยงาน"
            ForeColor       =   &H00FF0000&
            Height          =   330
            Left            =   945
            TabIndex        =   25
            Top             =   330
            Width           =   720
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่ พ.1-28"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   150
            TabIndex        =   24
            Top             =   720
            Width           =   1515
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
         Begin VB.Label lblDate101 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ พ.1-28"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   645
            TabIndex        =   22
            Top             =   1110
            Width           =   1020
         End
         Begin VB.Label lblAmt 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "จำนวนเงิน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   900
            TabIndex        =   21
            Top             =   1860
            Width           =   765
         End
         Begin VB.Label lblAmtTo 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3390
            TabIndex        =   20
            Top             =   1860
            Width           =   285
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   4275
         Left            =   0
         TabIndex        =   15
         Top             =   2340
         Width           =   9210
         _ExtentX        =   16245
         _ExtentY        =   7541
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
         FormatStyle(1)  =   "frmACCS302_1.frx":1010
         FormatStyle(2)  =   "frmACCS302_1.frx":116C
         FormatStyle(3)  =   "frmACCS302_1.frx":121C
         FormatStyle(4)  =   "frmACCS302_1.frx":12D0
         FormatStyle(5)  =   "frmACCS302_1.frx":13A8
         FormatStyle(6)  =   "frmACCS302_1.frx":1460
         ImageCount      =   0
         PrinterProperties=   "frmACCS302_1.frx":1540
      End
   End
End
Attribute VB_Name = "frmACCS302_1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS302_1"
Private Const SCREEN_ID = "ACCS302_1"
Private Const TITLE_NAME = "ค้นหาข้อมูลใบสั่งซื้อ/ใบสั่งจ้าง (พ.1-28)"
Private CountAct As Long
Private Const CONST_REQ_REF_OPTION = 1
Private Const INDEX_FROM As Integer = 0
Private Const INDEX_TO As Integer = 1

Private mClsOrg As clsOrg

Private Enum COL
   C_DOC_DATE = 0
   C_DOC_NO
   C_REQ_NAME
   C_REQ_AMT
   C_VL_ID
   C_REF_TYPE
   C_REF_ID
   C_PAY_PERIOD_NO
   C_DEBIT_REQ_TYPE
   C_COUNT
End Enum

Private Enum SCOL
   C_ID = 0
   C_CUS_CODE
   C_CUS_NAME
   C_COUNT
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
Private VlId As String
Private RefId As String
Private docNo As String
Private RefType As Integer
Private InputDate As String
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
      InputDate = out_C_DOC_DATE(grdData.row - 1)
      docNo = out_C_DOC_NO(grdData.row - 1)
      RefId = out_C_REF_ID(grdData.row - 1)
      RefType = out_C_REF_TYPE(grdData.row - 1)
      VlId = out_C_VL_ID(grdData.row - 1)
      mPayPeriodNo = out_C_PAY_PERIOD_NO(grdData.row - 1)
      mDebitReqType = out_C_DEBIT_REQ_TYPE(grdData.row - 1)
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
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
 
      Call OnCmdOrgClick(mskOrg, txtOrgName, mClsOrg)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFind_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle

   Call GetGridData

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

Private Sub cmdFindSupplier_Click()
On Error GoTo ErrHandle
Dim frm As frmACCS142
Set frm = New frmACCS142
frm.Show vbModal
If frm.P_SELECTED Then
   txtSupplierId.Text = frm.P_SUPPLIER_CODE
   mSUPPLIER_ID = frm.P_SUPPLIER_ID
   txtCusName.Text = frm.P_SUPPLIER_NAME
   mLock.UnlockUI
   If txtSupplierId.Enabled Then txtSupplierId.SetFocus
End If

Unload frm

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdFindSupplier_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdFindSupplier_Click", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set mClsOrg = New clsOrg
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   
   Me.tag = SCREEN_ID

   Call InitForm_Style(Me, True, True)
   Call initGrid
   m_CANCEL = True

   mClsOrg.ORG_ID = gUser.ORG_ID
   cmdCalen.Picture = LoadResPicture("CALENDAR", 0)
   cmdCalenTo.Picture = LoadResPicture("CALENDAR", 0)
   
   mskOrg.Text = Format_Org(gUser.ORG_FULLCODE)
   txtOrgName.Text = gUser.ORG_NAME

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
   Call gErrhandler.LogError(MODULE_NAME, "cmdCalen_Click")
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

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   m_TotalWidth = 19

   Call Grid_Init_Default(grdData, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ พ.1-28", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้ขาย", 8, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 3, jgexAlignRight)
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   Call mCArray.Init(4)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   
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
Dim RowCount As Long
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
   mFROM_DOC_DATE = DateDMY2YMD(mskDate(0).Text)
   mTO_DOC_DATE = DateDMY2YMD(mskDate(1).Text)
   pSASD = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "REQ_REF", mREQ_REF) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mClsOrg.ORG_ID) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", Trim$(txtDocNo.Text)) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FROM_DOC_DATE", mFROM_DOC_DATE) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TO_DOC_DATE", mTO_DOC_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SUPPLIER_ID", mSUPPLIER_ID) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REQ_NAME", mREQ_NAME) Then: GoTo BEFORE_EXIT
   
   If UnFormat_Number(txtAmtFrom.Text) <> "0.00" Or UnFormat_Number(txtAmtTo.Text) <> "0.00" Then
      If Not SASDAddVar(gSaSc, pSASD, "FROM_DOC_AMT", UnFormat_Number(txtAmtFrom.Text)) Then: GoTo BEFORE_EXIT
   End If
   
   If UnFormat_Number(txtAmtTo.Text) <> "0.00" Then
      If Not SASDAddVar(gSaSc, pSASD, "TO_DOC_AMT", UnFormat_Number(txtAmtTo.Text)) Then: GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSaSc, pSASD, "VL_DOC_STATUS", "N") Then: GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A3_LstForRequest", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
      
   If Not SASDShow_Return_Get(gSaSc, rcode) Then: GoTo BEFORE_EXIT
      
   sData = gSaSc.SASDGetValue(rcode, "ROW_COUNT")
   RowCount = val(sData)
  
   Set cls = New clsPipeData
   
   If Not cls.Init(gSaSc, ColumnPipe, RowCount, COL.C_COUNT, rcode) Then GoTo BEFORE_EXIT
      
   ReDim pData(COL.C_COUNT - 1) As String
   
   ReDim out_C_REF_ID(RowCount) As String
   ReDim out_C_DOC_DATE(RowCount) As String
   ReDim out_C_DOC_NO(RowCount) As String
   ReDim out_C_VL_ID(RowCount) As String
   ReDim out_C_REF_TYPE(RowCount) As Integer
   ReDim out_C_PAY_PERIOD_NO(RowCount) As String
   ReDim out_C_DEBIT_REQ_TYPE(RowCount) As String
   
   Call cls.SetValue(COL.C_VL_ID, "VL_ID")
   Call cls.SetValue(COL.C_REF_TYPE, "REF_TYPE")
   Call cls.SetValue(COL.C_REF_ID, "REF_ID")
   Call cls.SetValue(COL.C_DOC_DATE, "DOC_DATE")
   Call cls.SetValue(COL.C_DOC_NO, "DOC_NO")
   Call cls.SetValue(COL.C_REQ_NAME, "REQ_NAME")
   Call cls.SetValue(COL.C_REQ_AMT, "REQ_AMT")
   Call cls.SetValue(COL.C_PAY_PERIOD_NO, "PAY_PERIOD_NO")
   Call cls.SetValue(COL.C_DEBIT_REQ_TYPE, "DEBIT_REQ_TYPE")

   For i = 0 To RowCount - 1
       out_C_VL_ID(i) = cls.GetValue(COL.C_VL_ID)
       out_C_DOC_DATE(i) = cls.GetValue(COL.C_DOC_DATE)
       out_C_REF_TYPE(i) = val(cls.GetValue(COL.C_REF_TYPE))
       out_C_REF_ID(i) = cls.GetValue(COL.C_REF_ID)
       out_C_DOC_NO(i) = cls.GetValue(COL.C_DOC_NO)
       out_C_PAY_PERIOD_NO(i) = cls.GetValue(COL.C_PAY_PERIOD_NO)
       out_C_DEBIT_REQ_TYPE(i) = cls.GetValue(COL.C_DEBIT_REQ_TYPE)
       
       pData(COL.C_DOC_DATE) = ThaiDate(out_C_DOC_DATE(i))
       pData(COL.C_DOC_NO) = FormatDocNoWithPayPeriodNo(out_C_DOC_NO(i), out_C_PAY_PERIOD_NO(i))
       pData(COL.C_REQ_NAME) = cls.GetValue(COL.C_REQ_NAME)
       pData(COL.C_REQ_AMT) = Format_Number(cls.GetValue(COL.C_REQ_AMT))
       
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
   Set frmACCS302_1 = Nothing
   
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
   cmdSelect.Enabled = False
   Call ClearData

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
         mskOrg.Text = mClsOrg.ORG_FULLCODE
         txtOrgName.Text = mClsOrg.ORG_NAME
         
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
   
   If Not AccValidate_Date_FromTo_Ex(mskDate(INDEX_FROM), mskDate(INDEX_TO), lblDate101.Caption & "(จาก)", lblDate101.Caption & "(ถึง)", False, False, False, enErrType) Then
      mLock.UnlockUI
      Select Case enErrType
         Case ERR_TYPE_FROM
            If mskDate(INDEX_FROM).Enabled Then
               mskDate(INDEX_FROM).SetFocus
            End If
         Case ERR_TYPE_TO
            If mskDate(INDEX_TO).Enabled Then
               mskDate(INDEX_TO).SetFocus
            End If
      End Select
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_TextBox_FromTo(txtAmtFrom, txtAmtTo, lblAmt.Caption & "(จาก)", lblAmt.Caption & "(ถึง)", False, False, TextBoxStyle_Number, enErrType) Then
      mLock.UnlockUI
      Select Case enErrType
         Case ERR_TYPE_FROM
            If txtAmtFrom.Enabled Then
               txtAmtFrom.SetFocus
            End If
         Case ERR_TYPE_TO
            If txtAmtTo.Enabled Then
               txtAmtTo.SetFocus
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

   If Not mREQ_REF = "" Then mREQ_REF = ""
   If Not mORG_ID = "" Then mORG_ID = ""
   If Not mDOC_NO = "" Then mDOC_NO = ""
   If Not mFROM_DOC_DATE = "" Then mFROM_DOC_DATE = ""
   If Not mTO_DOC_DATE = "" Then mTO_DOC_DATE = ""
   If Not mSUPPLIER_ID = "" Then mSUPPLIER_ID = ""
   If Not mREQ_NAME = "" Then mREQ_NAME = ""
   If Not mFROM_DOC_AMT = "" Then mFROM_DOC_AMT = ""
   If Not mTO_DOC_AMT = "" Then mTO_DOC_AMT = ""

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
   txtOrgName.Text = ""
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

Private Sub mskOrg_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim sOrgName As String
   

   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   If Not Trim$(mskOrg.Text) = gConstOrgFormat Then
      If GetOrg_Acc(mClsOrg, mskOrg) Then
         txtOrgName.Text = mClsOrg.ORG_NAME
         mskOrg.Text = mClsOrg.ORG_FULLCODE
      End If
         
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_KeyPress")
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
   
BEFORE_EXIT:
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

BEFORE_EXIT:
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

Private Sub txtAmtFrom_Change()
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

Private Sub txtAmtTo_Change()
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

Private Sub txtSupplierId_Change()
On Error GoTo ErrHandle
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtSupplierId_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSupplierId_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not KeyAscii = 13 Then GoTo BEFORE_EXIT
   
   If txtSupplierId.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblSupplier.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtSupplierId.Visible And txtSupplierId.Enabled Then
         txtSupplierId.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtSupplierId.Text, "รหัสผู้ขาย", 4, 4, True, False) Then
      mLock.UnlockUI
      If txtSupplierId.Visible And txtSupplierId.Enabled Then
         txtSupplierId.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not LoadGetPayee Then
      mSUPPLIER_ID = ""
      txtCusName.Text = ""
      mLock.UnlockUI
      If txtSupplierId.Visible And txtSupplierId.Enabled Then
         txtSupplierId.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtSupplierId_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function LoadGetPayee() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim pData() As String
Dim sServiceName As String
Dim i As Long
Dim cls As clsPipeData

LoadGetPayee = False

   sServiceName = "A1_LstSupplier"
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mClsOrg.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SUPPLIER_CODE", Trim$(txtSupplierId.Text)) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   RowCount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))
   
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, ColumnPipe, RowCount, SCOL.C_COUNT, rcode)
   
   Call cls.SetValue(SCOL.C_ID, "SUPPLIER_ID")
   Call cls.SetValue(SCOL.C_CUS_CODE, "SUPPLIER_CODE")
   Call cls.SetValue(SCOL.C_CUS_NAME, "SUPPLIER_NAME")
      
   mSUPPLIER_ID = cls.GetValue(SCOL.C_ID)
   txtSupplierId.Text = cls.GetValue(SCOL.C_CUS_CODE)
   txtCusName.Text = cls.GetValue(SCOL.C_CUS_NAME)

   mLock.UnlockUI
   If txtSupplierId.Enabled Then txtSupplierId.SetFocus

LoadGetPayee = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadGetPayee")
   Err.Raise gErrhandler.LastErrNo, "LoadGetPayee", gErrhandler.LastErrMsg
End Function
