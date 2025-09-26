VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS309_1 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ข้อมูลเช็ค [ACCS309_1]"
   ClientHeight    =   7065
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   9495
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7065
   ScaleWidth      =   9495
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdFind 
      Caption         =   "..."
      Enabled         =   0   'False
      Height          =   315
      Left            =   2610
      TabIndex        =   1
      Top             =   300
      Width           =   375
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   2745
      Left            =   57
      TabIndex        =   19
      Top             =   30
      Width           =   9380
      Begin VB.OptionButton optCheque1 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เช็คที่จัดทำขึ้นเอง"
         Height          =   195
         Left            =   4275
         TabIndex        =   4
         Top             =   750
         Width           =   1665
      End
      Begin VB.OptionButton optCheque2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เช็คจากการรับชำระ"
         Height          =   375
         Left            =   1785
         TabIndex        =   3
         Top             =   660
         Width           =   1815
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   375
         Left            =   7740
         TabIndex        =   15
         Top             =   285
         Width           =   1335
      End
      Begin VB.CommandButton cmdCalento 
         Height          =   315
         Left            =   5010
         Style           =   1  'Graphical
         TabIndex        =   10
         Top             =   1500
         Width           =   375
      End
      Begin VB.CommandButton cmdCalen 
         Height          =   315
         Left            =   2970
         Style           =   1  'Graphical
         TabIndex        =   8
         Top             =   1500
         Width           =   375
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   375
         Left            =   7740
         TabIndex        =   16
         Top             =   690
         Width           =   1335
      End
      Begin EMS.SmartTextBox txtRCP_NO 
         Height          =   315
         Left            =   1785
         TabIndex        =   5
         Top             =   1110
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxLength       =   20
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
         Left            =   1785
         TabIndex        =   7
         Top             =   1500
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDateTo 
         Height          =   315
         Left            =   3825
         TabIndex        =   9
         Top             =   1500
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
         Text            =   "สำนักเครื่องกลและสื่อสาร"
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
         Enabled         =   0   'False
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtReq_no 
         Height          =   315
         Left            =   4275
         TabIndex        =   6
         Top             =   1110
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxLength       =   20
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
      Begin EMS.SmartTextBox txtCheque_NO 
         Height          =   315
         Left            =   1785
         TabIndex        =   11
         Top             =   1890
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin EMS.SmartTextBox txtCheque_NO_to 
         Height          =   315
         Left            =   3825
         TabIndex        =   12
         Top             =   1890
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin EMS.SmartTextBox txtMoneyAMT 
         Height          =   315
         Left            =   1785
         TabIndex        =   13
         Top             =   2280
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
         DisableForeColor=   0
         InputStyle      =   2
         MaxValue        =   9999999999999.99
         MaxLength       =   20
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
      Begin EMS.SmartTextBox txtMoneyAMT_to 
         Height          =   315
         Left            =   3810
         TabIndex        =   14
         Top             =   2280
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
         DisableForeColor=   0
         InputStyle      =   2
         MaxValue        =   9999999999999.99
         MaxLength       =   20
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
      Begin VB.Label Label8 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่เช็ค"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   900
         TabIndex        =   30
         Top             =   1950
         Width           =   765
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ประเภท"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   930
         TabIndex        =   29
         Top             =   720
         Width           =   735
      End
      Begin VB.Label lblOrg 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "หน่วยงาน"
         ForeColor       =   &H00FF0000&
         Height          =   330
         Left            =   945
         TabIndex        =   28
         Top             =   330
         Width           =   720
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่ใบเสร็จรับเงิน"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   150
         TabIndex        =   27
         Top             =   1170
         Width           =   1515
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   330
         Left            =   3285
         TabIndex        =   26
         Top             =   1560
         Width           =   420
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่เช็ค"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   165
         TabIndex        =   25
         Top             =   1560
         Width           =   1500
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่ฎีกา"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3510
         TabIndex        =   24
         Top             =   1170
         Width           =   675
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3420
         TabIndex        =   23
         Top             =   1950
         Width           =   285
      End
      Begin VB.Label Label9 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "จำนวนเงิน"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   900
         TabIndex        =   22
         Top             =   2340
         Width           =   765
      End
      Begin VB.Label Label10 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3420
         TabIndex        =   21
         Top             =   2340
         Width           =   285
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   8100
      TabIndex        =   20
      Top             =   6660
      Width           =   1335
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   60
      TabIndex        =   18
      Top             =   6660
      Width           =   1335
   End
   Begin GridEX20.GridEX grdData 
      Height          =   3780
      Left            =   60
      TabIndex        =   17
      Top             =   2820
      Width           =   9375
      _ExtentX        =   16536
      _ExtentY        =   6668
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
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmACCS309_1.frx":0000
      FormatStyle(2)  =   "frmACCS309_1.frx":015C
      FormatStyle(3)  =   "frmACCS309_1.frx":020C
      FormatStyle(4)  =   "frmACCS309_1.frx":02C0
      FormatStyle(5)  =   "frmACCS309_1.frx":0398
      FormatStyle(6)  =   "frmACCS309_1.frx":0450
      FormatStyle(7)  =   "frmACCS309_1.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmACCS309_1.frx":0550
   End
End
Attribute VB_Name = "frmACCS309_1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS309_1"
Private Const SCREEN_ID = "ACCS309_1"
Private Const TITLE_NAME = "ข้อมูลการขอเบิกเงิน"
Private CountAct As Long
Private sOrgCode As String
Private sOrgName As String
Private sOrgID As String
Private iMode As Enum_ScrMode
Private mClsOrg As New clsOrg

Private out_CQ_ID() As String
Private out_A2_CQ_ID() As String
Private out_CQ_DATE() As String
Private out_CQ_NO() As String
Private out_PAYEE() As String
Private out_CQ_AMT() As String
Private out_RCP_DATE() As String
Private out_BOOK_BANK_TYPE() As String

Private sCheque_ID As String
Private sA2_Cheque_ID As String
Private ChequeDate As String
Private ChequeNo As String
Private payTo As String
Private chequeAmt As String
Private reqNO As String
Private rcpNO As String
Private sRcpDate As String
Private sBookBankType As String

Private Enum COL
      CHEQUE_DATE
      CHEQUE_NO
      PAYEE
      CHEQUE_AMT
      REQ_NO
      RCP_NO
      CHEQUE_ID
      A2_CHEQUE_ID
      RCP_DATE
      BOOK_BANK_TYPE
      count
End Enum

Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private engine As String
Dim blnEOF As Boolean
Private m_CANCEL As Boolean

Public Property Get SelectCancel() As Boolean
   SelectCancel = m_CANCEL
End Property

Public Property Get gCheque_ID() As String
   gCheque_ID = sCheque_ID
End Property

Public Property Get gA2_Cheque_ID() As String
   gA2_Cheque_ID = sA2_Cheque_ID
End Property

Public Property Get gChequeDate() As String
   gChequeDate = ChequeDate
End Property

Public Property Get gcheque_NO() As String
   gcheque_NO = ChequeNo
End Property

Public Property Get gPayee() As String
   gPayee = payTo
End Property

Public Property Get gChequeAmt() As String
   gChequeAmt = chequeAmt
End Property

Public Property Get gRcpDate() As String
   gRcpDate = sRcpDate
End Property

Public Property Get gBookBankType() As String
   gBookBankType = sBookBankType
End Property

Private Sub cmdClear_Click()
      Call ClearField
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
End Sub

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle

   If mCArray.ItemCount <= 0 Then GoTo BEFORE_EXIT

   sCheque_ID = out_CQ_ID(grdData.row - 1)
   sA2_Cheque_ID = out_A2_CQ_ID(grdData.row - 1)
   ChequeDate = out_CQ_DATE(grdData.row - 1)
   ChequeNo = out_CQ_NO(grdData.row - 1)
   payTo = out_PAYEE(grdData.row - 1)
   chequeAmt = out_CQ_AMT(grdData.row - 1)
   sRcpDate = ThaiDate(out_RCP_DATE(grdData.row - 1))
   sBookBankType = out_BOOK_BANK_TYPE(grdData.row - 1)

   m_CANCEL = False
   Call DoExit

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSelect_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   ClearGrid
   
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

Private Sub mskDate_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightMaskEdBox(mskDate)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDateTo_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   ClearGrid

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDateTo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDateTo_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightMaskEdBox(mskDateTo)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDateTo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   txtOrgName.Text = ""
   ClearGrid
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_Change")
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

   If Not LoadData Then
      mCArray.Clear
      mCGridEx.Rebind
      cmdSelect.Enabled = False
      grdData.Enabled = False
      GoTo BEFORE_EXIT
   End If
   cmdSelect.Enabled = True
   grdData.Enabled = True
   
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
   
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   Me.tag = SCREEN_ID
   Call InitForm_Style(Me, True, True)
   Call initGrid
  
   optCheque2.value = True
   txtRCP_NO.Enabled = True
   mskOrg.Text = Format_Org(gUser.ORG_FULLCODE)
   txtOrgName.Text = gUser.ORG_NAME
   cmdFind.Enabled = False
   cmdCalen.Picture = LoadResPicture("CALENDAR", 0)
   cmdCalento.Picture = LoadResPicture("CALENDAR", 0)
   cmdSelect.Enabled = False
   grdData.Enabled = False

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
   
   Call ClickCalendar(mskDate)
   If Not mLock Is Nothing Then mLock.UnlockUI
   If mskDate.Enabled Then mskDate.SetFocus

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
   
Call ClickCalendar(mskDateTo)
If Not mLock Is Nothing Then mLock.UnlockUI
If mskDate.Enabled Then mskDate.SetFocus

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
m_TotalWidth = 23
   Call Grid_Init_Default(grdData, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เช็ค", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เช็ค", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สั่งจ่าย", 8, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 3, jgexAlignRight)
     Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อ้างอิงฎีกา", 3, jgexAlignCenter)
     Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อ้างอิงใบเสร็จฯ", 3, jgexAlignCenter)

   
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)

   Call mCArray.Init(6)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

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
Dim retCode As String
Dim i As Long
Dim pCode As String
Dim pMsg As String
Dim cls As clsPipeData
Dim sCHEQUE_TYPE As String
 
   LoadData = False
   
   If optCheque2.value = True Then
      sCHEQUE_TYPE = "2"
   ElseIf optCheque1.value = True Then
      sCHEQUE_TYPE = "1"
   End If
   sOrgID = gUser.ORG_ID
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", sOrgID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REF_CHEQUE_FLAG", sCHEQUE_TYPE) Then GoTo BEFORE_EXIT
   If sCHEQUE_TYPE = "2" Then
      If Not SASDAddVar(gSaSc, pSASD, "RCP_NO", Trim$(txtRCP_NO.Text)) Then GoTo BEFORE_EXIT
   ElseIf sCHEQUE_TYPE = "1" Then
      If Not SASDAddVar(gSaSc, pSASD, "REQ_NO", Trim$(txtReq_no.Text)) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, pSASD, "FROM_CHEQUE_DATE", DateDMY2YMD(mskDate.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TO_CHEQUE_DATE", DateDMY2YMD(mskDateTo.Text)) Then GoTo BEFORE_EXIT
   If UnFormat_Number(txtMoneyAMT.Text) > 0 Then
      If Not SASDAddVar(gSaSc, pSASD, "FROM_CHEQUE_AMT", UnFormat_Number(txtMoneyAMT.Text)) Then GoTo BEFORE_EXIT
   End If
   If UnFormat_Number(txtMoneyAMT_to.Text) > 0 Then
      If Not SASDAddVar(gSaSc, pSASD, "TO_CHEQUE_AMT", UnFormat_Number(txtMoneyAMT_to.Text)) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, pSASD, "FROM_CHEQUE_NO", Trim$(txtCheque_NO.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TO_CHEQUE_NO", Trim$(txtCheque_NO_to.Text)) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, "A3_LstChequeForBankTrans", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT


   RowCount = val(SASDGetValue(gSaSc, rcode, row_count))

   Set cls = New clsPipeData
   Call cls.Init(gSaSc, columnpipe, RowCount, COL.count, rcode)
   Call cls.SetValue(COL.CHEQUE_DATE, "CHEQUE_DATE")
   Call cls.SetValue(COL.CHEQUE_NO, "CHEQUE_NO")
   Call cls.SetValue(COL.PAYEE, "PAYEE")
   Call cls.SetValue(COL.CHEQUE_AMT, "CHEQUE_AMT")
   Call cls.SetValue(COL.REQ_NO, "REQ_NO")
   Call cls.SetValue(COL.RCP_NO, "RCP_NO")
   Call cls.SetValue(COL.CHEQUE_ID, "CHEQUE_ID")
   Call cls.SetValue(COL.A2_CHEQUE_ID, "A2_CHEQUE_ID")
   Call cls.SetValue(COL.RCP_DATE, "RCP_DATE")
   Call cls.SetValue(COL.BOOK_BANK_TYPE, "BOOK_BANK_TYPE")

   mCArray.Clear
   
   ReDim out_CQ_ID(RowCount)
   ReDim out_A2_CQ_ID(RowCount)
   ReDim out_CQ_DATE(RowCount)
   ReDim out_CQ_NO(RowCount)
   ReDim out_PAYEE(RowCount)
   ReDim out_CQ_AMT(RowCount)
   ReDim out_RCP_DATE(RowCount)
   ReDim out_BOOK_BANK_TYPE(RowCount)
   
   ReDim pData(COL.count) As String
   For i = 0 To RowCount - 1
      out_CQ_ID(i) = cls.GetValue(COL.CHEQUE_ID)
      out_A2_CQ_ID(i) = cls.GetValue(COL.A2_CHEQUE_ID)
      out_CQ_DATE(i) = ThaiDate(cls.GetValue(COL.CHEQUE_DATE))
      out_CQ_NO(i) = cls.GetValue(COL.CHEQUE_NO)
      out_PAYEE(i) = cls.GetValue(COL.PAYEE)
      out_CQ_AMT(i) = cls.GetValue(COL.CHEQUE_AMT)
      out_RCP_DATE(i) = cls.GetValue(COL.RCP_DATE)
      out_BOOK_BANK_TYPE(i) = cls.GetValue(COL.BOOK_BANK_TYPE)
      
      pData(COL.CHEQUE_DATE) = out_CQ_DATE(i)
      pData(COL.CHEQUE_NO) = out_CQ_NO(i)
      pData(COL.PAYEE) = out_PAYEE(i)
      pData(COL.CHEQUE_AMT) = Format_Number(out_CQ_AMT(i))
      pData(COL.REQ_NO) = cls.GetValue(COL.REQ_NO)
      pData(COL.RCP_NO) = cls.GetValue(COL.RCP_NO)
      pData(COL.RCP_DATE) = out_RCP_DATE(i)
      pData(COL.BOOK_BANK_TYPE) = out_BOOK_BANK_TYPE(i)
      mCArray.Add pData
   Next i

   mCGridEx.Rebind
   LoadData = True

BEFORE_EXIT:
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
   Set frmACCS309_1 = Nothing
   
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
   
   
   If mCArray.ItemCount <= 0 Then GoTo BEFORE_EXIT

   sCheque_ID = out_CQ_ID(grdData.row - 1)
   sA2_Cheque_ID = out_A2_CQ_ID(grdData.row - 1)
   ChequeDate = out_CQ_DATE(grdData.row - 1)
   ChequeNo = out_CQ_NO(grdData.row - 1)
   payTo = out_PAYEE(grdData.row - 1)
   chequeAmt = out_CQ_AMT(grdData.row - 1)
   sRcpDate = ThaiDate(out_RCP_DATE(grdData.row - 1))
   
   
   m_CANCEL = False
   Call DoExit

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   Dim enErrType As Enum_ErrorType

   ValidateData = False
   Set mClsOrg = New clsOrg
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
   
   If Not AccValidate_Date_FromTo_Ex(mskDate, mskDateTo, "วันที่เช็ค (จาก)", "วันที่เช็ค (ถึง)", False, False, False, enErrType) Then
      mLock.UnlockUI
      Select Case enErrType
         Case ERR_TYPE_FROM
            If mskDate.Enabled Then
               mskDate.SetFocus
            End If
         Case ERR_TYPE_TO
            If mskDateTo.Enabled Then
               mskDateTo.SetFocus
            End If
      End Select
      GoTo BEFORE_EXIT
   End If

   
   ValidateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub optCheque2_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   ClearGrid

   txtReq_no.Text = ""
   txtReq_no.Enabled = False
   txtRCP_NO.Enabled = True


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDateTo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optCheque1_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   ClearGrid
   txtReq_no.Enabled = True
   txtRCP_NO.Text = ""
   txtRCP_NO.Enabled = False


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDateTo_Change")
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
   cmdSelect.Enabled = False
   grdData.Enabled = False


End Sub

Private Sub ClearField()
On Error GoTo ErrHandle
   Dim obj As control
   
   txtRCP_NO.Text = ""
   txtReq_no.Text = ""
   For Each obj In Me
      If obj.Enabled = True Then
         If TypeOf obj Is SmartTextBox Then
            obj.Text = ""
         ElseIf TypeOf obj Is MaskEdBox Then
            obj.Text = ClearMskEd(obj)
         End If
      End If
'skipObj:
   Next
   
   optCheque2.value = True
   optCheque1.value = False
   
   ClearGrid
   mLock.UnlockUI: If mskOrg.Enabled Then mskOrg.SetFocus
   
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub




Private Sub txtCheque_NO_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   ClearGrid

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtCheque_NO_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtCheque_NO_to_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   ClearGrid

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtCheque_NO_to_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtMoneyAMT_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   ClearGrid

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtMoneyAMT_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMoneyAMT_to_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   ClearGrid

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtMoneyAMT_to_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRCP_NO_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   ClearGrid

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRCP_NO_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtReq_no_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   ClearGrid

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtReq_no_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

