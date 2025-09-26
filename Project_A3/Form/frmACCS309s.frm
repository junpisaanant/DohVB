VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS309s 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ข้อมูลการนำฝากเงิน - ถอนเงิน [ACCS309s]"
   ClientHeight    =   7065
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   11145
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7065
   ScaleWidth      =   11145
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   2535
      Left            =   72
      TabIndex        =   21
      Top             =   30
      Width           =   11000
      Begin VB.ComboBox cboBookBank 
         Height          =   315
         Left            =   1275
         Style           =   2  'Dropdown List
         TabIndex        =   3
         Top             =   750
         Width           =   6165
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   375
         Left            =   9540
         TabIndex        =   18
         Top             =   750
         Width           =   1335
      End
      Begin VB.CommandButton cmdCalen 
         Height          =   315
         Left            =   2460
         Style           =   1  'Graphical
         TabIndex        =   5
         Top             =   1170
         Width           =   375
      End
      Begin VB.CommandButton cmdCalenTo 
         Height          =   315
         Left            =   4470
         Style           =   1  'Graphical
         TabIndex        =   7
         Top             =   1170
         Width           =   375
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   375
         Left            =   9540
         TabIndex        =   17
         Top             =   315
         Width           =   1335
      End
      Begin VB.CommandButton cmdFind 
         Caption         =   "..."
         Height          =   315
         Left            =   2040
         TabIndex        =   1
         Top             =   300
         Width           =   375
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   525
         Left            =   60
         TabIndex        =   25
         Top             =   1500
         Width           =   6675
         Begin VB.OptionButton optBankTransf 
            BackColor       =   &H00FFFFFF&
            Caption         =   "โอนเงิน"
            Height          =   375
            Left            =   4680
            TabIndex        =   35
            Top             =   120
            Width           =   885
         End
         Begin VB.OptionButton optIncrease 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถอนรายได้ดอกเบี้ย"
            Height          =   375
            Left            =   1980
            TabIndex        =   34
            Top             =   120
            Width           =   1755
         End
         Begin VB.OptionButton optDeposite 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ฝาก"
            Height          =   375
            Left            =   1260
            TabIndex        =   8
            Top             =   120
            Width           =   645
         End
         Begin VB.OptionButton optWithdraw 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถอน"
            Height          =   375
            Left            =   3870
            TabIndex        =   9
            Top             =   120
            Width           =   675
         End
         Begin VB.OptionButton optDepWith 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ทั้งหมด"
            Height          =   375
            Left            =   5700
            TabIndex        =   10
            Top             =   120
            Value           =   -1  'True
            Width           =   855
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประเภทรายการ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   60
            TabIndex        =   26
            Top             =   180
            Width           =   1095
         End
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   525
         Left            =   6810
         TabIndex        =   23
         Top             =   1500
         Width           =   3795
         Begin VB.OptionButton optCheque 
            BackColor       =   &H00FFFFFF&
            Caption         =   "เช็ค"
            Height          =   375
            Left            =   1950
            TabIndex        =   12
            Top             =   120
            Width           =   675
         End
         Begin VB.OptionButton optCash 
            BackColor       =   &H00FFFFFF&
            Caption         =   "เงินสด"
            Height          =   375
            Left            =   930
            TabIndex        =   11
            Top             =   120
            Width           =   765
         End
         Begin VB.OptionButton optAllCashChe 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ทั้งหมด"
            Height          =   375
            Left            =   2820
            TabIndex        =   13
            Top             =   120
            Value           =   -1  'True
            Width           =   1155
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประเภท"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   180
            TabIndex        =   24
            Top             =   180
            Width           =   675
         End
      End
      Begin EMS.SmartTextBox txtChequeNO 
         Height          =   315
         Left            =   5835
         TabIndex        =   16
         Top             =   2040
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   12632256
         DisableForeColor=   0
         MaxLength       =   8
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
         Left            =   1275
         TabIndex        =   4
         Top             =   1170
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
         Left            =   3285
         TabIndex        =   6
         Top             =   1170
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
         Left            =   2460
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   315
         Width           =   4965
         _ExtentX        =   8758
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
         Left            =   1275
         TabIndex        =   0
         Top             =   315
         Width           =   720
         _ExtentX        =   1270
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtChequeAmt 
         Height          =   315
         Left            =   1275
         TabIndex        =   14
         Top             =   2040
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
      Begin EMS.SmartTextBox txtChequeAmtTo 
         Height          =   315
         Left            =   3285
         TabIndex        =   15
         Top             =   2040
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
      Begin VB.Label Label9 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   2820
         TabIndex        =   33
         Top             =   2100
         Width           =   375
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่"
         ForeColor       =   &H00000000&
         Height          =   330
         Left            =   405
         TabIndex        =   32
         Top             =   1200
         Width           =   810
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   330
         Left            =   2775
         TabIndex        =   31
         Top             =   1200
         Width           =   420
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่เช็ค"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4950
         TabIndex        =   30
         Top             =   2100
         Width           =   825
      End
      Begin VB.Label lblOrg 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "หน่วยงาน"
         ForeColor       =   &H00FF0000&
         Height          =   330
         Left            =   495
         TabIndex        =   29
         Top             =   360
         Width           =   720
      End
      Begin VB.Label lblAmt 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "จำนวนเงิน"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   360
         TabIndex        =   28
         Top             =   2100
         Width           =   855
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "บัญชีธนาคาร"
         ForeColor       =   &H00000000&
         Height          =   330
         Left            =   45
         TabIndex        =   27
         Top             =   780
         Width           =   1170
      End
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   63
      TabIndex        =   20
      Top             =   6630
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   9728
      TabIndex        =   22
      Top             =   6630
      Width           =   1335
   End
   Begin GridEX20.GridEX grdData 
      Height          =   3980
      Left            =   75
      TabIndex        =   19
      Top             =   2595
      Width           =   10995
      _ExtentX        =   19394
      _ExtentY        =   7011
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
      FormatStyle(1)  =   "frmACCS309s.frx":0000
      FormatStyle(2)  =   "frmACCS309s.frx":015C
      FormatStyle(3)  =   "frmACCS309s.frx":020C
      FormatStyle(4)  =   "frmACCS309s.frx":02C0
      FormatStyle(5)  =   "frmACCS309s.frx":0398
      FormatStyle(6)  =   "frmACCS309s.frx":0450
      FormatStyle(7)  =   "frmACCS309s.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmACCS309s.frx":0550
   End
End
Attribute VB_Name = "frmACCS309s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS309s"
Private Const SCREEN_ID = "ACCS309s"
Private Const TITLE_NAME = "ข้อมูลการนำฝากเงิน - ถอนเงิน"
Private CountAct As Long
Private sOrgCode As String
Private sOrgID As String
Private sOrgName As String
Private mClsOrg As clsOrg

Private mBankTransID As String
Private mTransDate As String
Private mBookBankId As String
Private mBookBankName As String
Private mTransType As String
Private mMoneyType As String
Private mTransAmt As String
Private mChequeNo As String

Private out_BANK_TRANS_ID() As String
Private out_TRANS_DATE() As String
Private out_BOOK_BANK_ID() As String
Private out_BOOK_BANK_NAME() As String
Private out_TRANS_TYPE() As String
Private out_MONEY_TYPE() As String
Private out_TRANS_AMT() As String
Private out_CHQ_NO() As String


Private TransDateFrom As String
Private TransDateTo As String
Private sBookBankID As String
Private sTrans_Type As String
Private sMoney_Type As String

Private Enum col
   TransDate
   BOOK_BANK_NAME
   TRANS_TYPE
   MONEY_TYPE
   TRANS_AMT
   CHEQUE_NO
   BANK_TRANS_ID
   BOOK_BANK_ID
   count
End Enum

Private mCGridEX As CGridEX
Private mCArray_BookBank As CgrdArray
Private mCArray As CgrdArray
Private engine As String
Private m_CANCEL As Boolean
Dim blnEOF As Boolean

Private Sub cboBookBank_Click()
         sBookBankID = mCArray_BookBank(cboBookBank.listindex + 1, COL_BOOK_BANK.BOOK_BANK_ID)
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
      sOrgID = mClsOrg.ORG_ID
      
End Sub

Private Sub cmdSearch_Click()
      On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not ValidateData Then GoTo BEFORE_EXIT

   If Not LoadData Then
      mCArray.Clear
      mCGridEX.Rebind
      cmdSelect.Enabled = False
      GoTo BEFORE_EXIT
   End If
   cmdSelect.Enabled = True
  
   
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


Private Sub cmdSelect_Click()
On Error GoTo ErrHandle
  
   If mCArray.ItemCount <= 0 Then GoTo BEFORE_EXIT
   
   
   mBankTransID = out_BANK_TRANS_ID(grdData.Row - 1)
   mBookBankId = out_BOOK_BANK_ID(grdData.Row - 1)
   mTransDate = out_TRANS_DATE(grdData.Row - 1)
   mBookBankName = out_BOOK_BANK_NAME(grdData.Row - 1)
   mTransType = out_TRANS_TYPE(grdData.Row - 1)
   mMoneyType = out_MONEY_TYPE(grdData.Row - 1)
   mTransAmt = out_TRANS_AMT(grdData.Row - 1)
   mChequeNo = out_CHQ_NO(grdData.Row - 1)
   
   m_CANCEL = False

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


Private Sub mskDate_Change()
   Call ClearGrid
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
   Call ClearGrid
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

Private Sub mskOrg_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightMaskEdBox(mskOrg)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optAllCashChe_Click()
   Call ClearGrid
   txtChequeNo.Enabled = True
End Sub

Private Sub optCash_Click()
   Call ClearGrid
   txtChequeNo.Enabled = False
   txtChequeNo.TabStop = False
End Sub

Private Sub optCheque_Click()
   Call ClearGrid
   txtChequeNo.Enabled = True
   txtChequeNo.TabStop = True
End Sub


Private Sub mskOrg_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
      txtOrgName.Text = ""
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
      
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

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   Me.tag = SCREEN_ID
   sOrgID = gUser.ORG_ID
   Call InitForm_Style(Me, True, True)
   Call initGrid
   Call LoadComboData
   If gUser.ORG_CENTER = "Y" Then
      cmdFind.Enabled = True
      mskOrg.Enabled = True
   ElseIf gUser.ORG_CENTER = "N" Then
      cmdFind.Enabled = False
      mskOrg.Enabled = False
   End If
   
   mskOrg.Text = Format_Org(gUser.ORG_FULLCODE)
   txtOrgName.Text = gUser.ORG_NAME
   cmdCalen.Picture = LoadResPicture("CALENDAR", 0)
   cmdCalento.Picture = LoadResPicture("CALENDAR", 0)
   cmdSelect.Enabled = False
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
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray
m_TotalWidth = 19
   Call Grid_Init_Default(grdData, True, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "บัญชีธนาคาร", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทรายการ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภท", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เช็ค", 3, jgexAlignLeft)

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)

   Call mCArray.Init(6)
   Call mCGridEX.InitObject(grdData, mCArray, , False)
   grdData.Columns(1).Width = 1600
   grdData.Columns(2).Width = 3000
   grdData.Columns(3).Width = 1300
   grdData.Columns(4).Width = 1200
   grdData.Columns(5).Width = 1600
   grdData.Columns(6).Width = 1600
   
   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True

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
Dim Rowcount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim pCode As String
Dim pMsg As String
Dim cls As clsPipeData

   LoadData = False
 
   mCArray.Clear
   If optDepWith.value Then
      sTrans_Type = "A"
   ElseIf optDeposite.value Then
      sTrans_Type = "D"
   ElseIf optIncrease.value Then
      sTrans_Type = "I"
   ElseIf optWithdraw.value Then
      sTrans_Type = "W"
   ElseIf optBankTransf.value Then
      sTrans_Type = "T"
   End If
   
   If optAllCashChe.value Then
      sMoney_Type = "A"
   ElseIf optCash.value Then
      sMoney_Type = "C"
   ElseIf optCheque.value Then
      sMoney_Type = "Q"
   End If

   TransDateFrom = DateDMY2YMD(mskDate.Text)
   TransDateTo = DateDMY2YMD(mskDateTo.Text)

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mskOrg.tag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BOOK_BANK_ID", sBookBankID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TRANS_TYPE", sTrans_Type) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "MONEY_TYPE", sMoney_Type) Then GoTo BEFORE_EXIT
   If TransDateFrom <> gConstMskDate Then
      If Not SASDAddVar(gSaSc, pSASD, "TRANS_DATE_FROM", TransDateFrom) Then GoTo BEFORE_EXIT
   End If
   If TransDateFrom <> gConstMskDate Then
      If Not SASDAddVar(gSaSc, pSASD, "TRANS_DATE_TO", TransDateTo) Then GoTo BEFORE_EXIT
   End If
   If (Trim$(UnFormat_Number(txtChequeAmt.Text)) <> "0.00" And Trim$(UnFormat_Number(txtChequeAmtTo.Text)) <> "0.00") Or Trim$(UnFormat_Number(txtChequeAmtTo.Text)) <> "0.00" Then
      If Not SASDAddVar(gSaSc, pSASD, "AMT_FROM", UnFormat_Number(txtChequeAmt.Text)) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "AMT_TO", UnFormat_Number(txtChequeAmtTo.Text)) Then GoTo BEFORE_EXIT
   End If
   If Not sMoney_Type = "C" Then
      If Not SASDAddVar(gSaSc, pSASD, "CHQ_NO", Trim$(txtChequeNo.Text)) Then GoTo BEFORE_EXIT
   End If
   If Not modUtil.CallService(gSaSc, "A3_SrhBankTrans", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   Rowcount = val(SASDGetValue(gSaSc, rcode, row_count))

   Set cls = New clsPipeData
   Call cls.Init(gSaSc, columnpipe, Rowcount, col.count, rcode)
   Call cls.SetValue(col.TransDate, "TRANS_DATE")
   Call cls.SetValue(col.BOOK_BANK_NAME, "BOOK_BANK_NAME")
   Call cls.SetValue(col.TRANS_TYPE, "TRANS_TYPE")
   Call cls.SetValue(col.MONEY_TYPE, "MONEY_TYPE")
   Call cls.SetValue(col.TRANS_AMT, "TRANS_AMT")
   Call cls.SetValue(col.CHEQUE_NO, "CHEQUE_NO")
   Call cls.SetValue(col.BANK_TRANS_ID, "BANK_TRANS_ID")
   Call cls.SetValue(col.BOOK_BANK_ID, "BOOK_BANK_ID")

   
   mCArray.Clear
   
ReDim out_BANK_TRANS_ID(Rowcount)
ReDim out_BOOK_BANK_ID(Rowcount)
ReDim out_TRANS_DATE(Rowcount)
ReDim out_BOOK_BANK_NAME(Rowcount)
ReDim out_TRANS_TYPE(Rowcount)
ReDim out_MONEY_TYPE(Rowcount)
ReDim out_TRANS_AMT(Rowcount)
ReDim out_CHQ_NO(Rowcount)

   
   ReDim pData(col.count) As String
   For i = 0 To Rowcount - 1
      out_BANK_TRANS_ID(i) = cls.GetValue(col.BANK_TRANS_ID)
      out_BOOK_BANK_ID(i) = cls.GetValue(col.BOOK_BANK_ID)
      out_TRANS_DATE(i) = ThaiDate(cls.GetValue(col.TransDate))
      out_BOOK_BANK_NAME(i) = cls.GetValue(col.BOOK_BANK_NAME)
      out_TRANS_TYPE(i) = cls.GetValue(col.TRANS_TYPE)
      out_MONEY_TYPE(i) = cls.GetValue(col.MONEY_TYPE)
      out_TRANS_AMT(i) = cls.GetValue(col.TRANS_AMT)
      out_CHQ_NO(i) = cls.GetValue(col.CHEQUE_NO)
   
   
      pData(col.TransDate) = out_TRANS_DATE(i)
      pData(col.BOOK_BANK_NAME) = out_BOOK_BANK_NAME(i)
      If out_TRANS_TYPE(i) = "D" Then
         pData(col.TRANS_TYPE) = "ฝาก"
      ElseIf out_TRANS_TYPE(i) = "I" Then
         pData(col.TRANS_TYPE) = "ถอนรายได้ดอกเบี้ย"
      ElseIf out_TRANS_TYPE(i) = "W" Then
         pData(col.TRANS_TYPE) = "ถอน"
      ElseIf out_TRANS_TYPE(i) = "T" Then
         pData(col.TRANS_TYPE) = "โอนเงิน"
      End If
      
      If out_MONEY_TYPE(i) = "C" Then
         pData(col.MONEY_TYPE) = "เงินสด"
      ElseIf out_MONEY_TYPE(i) = "Q" Then
         pData(col.MONEY_TYPE) = "เช็ค"
      ElseIf out_MONEY_TYPE(i) = "T" Then
         pData(col.MONEY_TYPE) = "โอนเงิน"
      End If
      
      pData(col.TRANS_AMT) = Format_Number(out_TRANS_AMT(i))
      pData(col.CHEQUE_NO) = out_CHQ_NO(i)

      mCArray.Add pData
   Next i

   mCGridEX.Rebind
   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function LoadComboData() As Boolean
On Error GoTo ErrHandle

   LoadComboData = False
      Call LoadCboBookBank(cboBookBank, mCArray_BookBank, "", mskOrg.tag)
      sBookBankID = mCArray_BookBank(cboBookBank.listindex + 1, COL_BOOK_BANK.BOOK_BANK_ID)
   LoadComboData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False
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
 
   If Not Validate_Date(mskDate.Text, False, , "วันที่", , False) Then
      mLock.UnlockUI
      If mskOrg.Visible And mskDate.Enabled Then mskDate.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDateTo.Text, False, , "วันที่ (ถึง)", , False) Then
      mLock.UnlockUI
      If mskOrg.Visible And mskDateTo.Enabled Then mskDateTo.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date_FromTo(mskDate.Text, mskDateTo.Text, "วันที่(จาก) ", "วันที่ (ถึง) ") Then
      mLock.UnlockUI
      If mskOrg.Visible And mskDate.Enabled Then mskDate.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If mskDate.Text <> gConstMskDate And mskDateTo.Text = gConstMskDate Then
      mskDateTo.Text = mskDate.Text
   End If
   
   If UnFormat_Number(txtChequeAmt.Text) <> "0.00" And UnFormat_Number(txtChequeAmtTo.Text) = "0.00" Then
      txtChequeAmtTo.Text = txtChequeAmt.Text
   End If
   
   If Not AccValidate_Number_FromTo(UnFormat_Number(txtChequeAmt.Text), UnFormat_Number(txtChequeAmtTo.Text), lblAmt.Caption & "(จาก)", lblAmt.Caption & "(ถึง)") Then
      mLock.UnlockUI
      If txtChequeAmt.Visible And txtChequeAmt.Enabled Then txtChequeAmt.SetFocus
      GoTo BEFORE_EXIT
   End If
   

   ValidateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub mskOrg_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set mClsOrg = New clsOrg
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   If Not Trim$(mskOrg.Text) = gConstOrgFormat Then
      If GetOrg_Acc(mClsOrg, mskOrg) Then
         txtOrgName.Text = mClsOrg.ORG_NAME
         mskOrg.Text = mClsOrg.ORG_FULLCODE
         mskOrg.tag = mClsOrg.ORG_ID
      End If
   End If
   Call LoadComboData
   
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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set frmACCS309s = Nothing
   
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
   
   mBankTransID = out_BANK_TRANS_ID(grdData.Row - 1)
   mBookBankId = out_BOOK_BANK_ID(grdData.Row - 1)
   mTransDate = out_TRANS_DATE(grdData.Row - 1)
   mBookBankName = out_BOOK_BANK_NAME(grdData.Row - 1)
   mTransType = out_TRANS_TYPE(grdData.Row - 1)
   mMoneyType = out_MONEY_TYPE(grdData.Row - 1)
   mTransAmt = out_TRANS_AMT(grdData.Row - 1)
   mChequeNo = out_CHQ_NO(grdData.Row - 1)
   
   m_CANCEL = False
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

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
   
   For Each obj In Me
      
      If TypeOf obj Is SmartTextBox And obj.name <> "txtOrgName" Then
         obj.Text = ""
      ElseIf TypeOf obj Is MaskEdBox And obj.name <> "mskOrg" Then
         obj.Text = ClearMskEd(obj)
      ElseIf TypeOf obj Is ComboBox Then
         If obj.Style = 0 Then
            obj.Text = ""
         ElseIf obj.Style = 3 Then
            obj.listindex = -1
         End If
      ElseIf TypeOf obj Is ComboSelect Then
         obj.Text = ""
      End If
      'cboBookBank.Clear
      cboBookBank.listindex = -1
      optAllCashChe.value = True
      optDepWith.value = True
      
   Next
      
   Call ClearGrid
      
   mLock.UnlockUI: If mskOrg.Enabled Then mskOrg.SetFocus
   
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   cmdSelect.Enabled = False
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Public Property Get SelectCancel() As Boolean
   SelectCancel = m_CANCEL
End Property

Public Property Get gBankTransID() As String
   gBankTransID = mBankTransID
End Property

Public Property Get gTransDate() As String
   gTransDate = mTransDate
End Property

Public Property Get gBookBankName() As String
   gBookBankName = mBookBankName
End Property

Public Property Get gBookBankID() As String
   gBookBankID = mBookBankId
End Property

Public Property Get gTransType() As String
   gTransType = mTransType
End Property

Public Property Get gMoneyType() As String
   gMoneyType = mMoneyType
End Property

Public Property Get gTransAmt() As String
   gTransAmt = mTransAmt
End Property

Public Property Get gChequeNO() As String
   gChequeNO = mChequeNo
End Property

Public Property Get gOrgID() As String
   gOrgID = sOrgID
End Property

Private Sub optDeposite_Click()
   Call ClearGrid
End Sub

Private Sub optDepWith_Click()
   Call ClearGrid
End Sub

Private Sub optWithdraw_Click()
   Call ClearGrid
End Sub

Private Sub txtChequeAmt_Change()
On Error GoTo ErrHandle
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtChequeAmt_Change")
   Err.Raise gErrhandler.LastErrNo, "txtChequeAmt_Change", gErrhandler.LastErrMsg
End Sub


Private Sub txtChequeAmtTo_Change()
On Error GoTo ErrHandle
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtChequeAmtTo_Change")
   Err.Raise gErrhandler.LastErrNo, "txtChequeAmtTo_Change", gErrhandler.LastErrMsg
End Sub

Private Sub txtChequeNo_Change()
On Error GoTo ErrHandle
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtChequeNO_Change")
   Err.Raise gErrhandler.LastErrNo, "txtChequeNO_Change", gErrhandler.LastErrMsg
End Sub

