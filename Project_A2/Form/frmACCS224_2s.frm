VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS224_2s 
   BackColor       =   &H80000014&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ข้อมูลใบบันทึกหลักฐานข้อตกลงซื้อสิ่งของจากการขายทอดตลาด"
   ClientHeight    =   6285
   ClientLeft      =   105
   ClientTop       =   675
   ClientWidth     =   9660
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6285
   ScaleWidth      =   9660
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1905
      Left            =   60
      TabIndex        =   3
      Top             =   30
      Width           =   9525
      Begin EMS.SmartTextBox txtDisposalDocNo 
         Height          =   315
         Left            =   5805
         TabIndex        =   22
         Top             =   720
         Width           =   2040
         _ExtentX        =   3598
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   375
         Left            =   8040
         TabIndex        =   6
         Top             =   720
         Width           =   1305
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   3255
         Style           =   1  'Graphical
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   1080
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   1
         Left            =   6930
         Style           =   1  'Graphical
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   1080
         Width           =   375
      End
      Begin EMS.SmartTextBox txtBidderName 
         Height          =   315
         Left            =   2130
         TabIndex        =   8
         Top             =   1440
         Width           =   5715
         _ExtentX        =   10081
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
      Begin EMS.SmartTextBox txtP126DocNo 
         Height          =   315
         Left            =   2130
         TabIndex        =   9
         Top             =   720
         Width           =   2040
         _ExtentX        =   3598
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
         Left            =   2130
         TabIndex        =   10
         Top             =   1080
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
         Left            =   5805
         TabIndex        =   11
         Top             =   1080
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
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Left            =   4320
         TabIndex        =   17
         Top             =   330
         Width           =   3525
         _ExtentX        =   6218
         _ExtentY        =   556
         BackColor       =   14737632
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
         Left            =   3690
         TabIndex        =   18
         TabStop         =   0   'False
         Top             =   330
         Width           =   615
         _ExtentX        =   1085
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
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   375
         Left            =   8040
         TabIndex        =   7
         Top             =   270
         Width           =   1305
      End
      Begin EMS.SmartTextBox txtBudgetYear 
         Height          =   315
         Left            =   2130
         TabIndex        =   19
         Top             =   330
         Width           =   615
         _ExtentX        =   1085
         _ExtentY        =   556
         Alignment       =   2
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
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่ใบประกาศ"
         Height          =   195
         Left            =   4545
         TabIndex        =   21
         Top             =   780
         Width           =   1185
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ปีงบประมาณที่ประกาศขาย"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   210
         TabIndex        =   20
         Top             =   390
         Width           =   1815
      End
      Begin VB.Label lblLocation 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "หน่วยงาน"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   2910
         TabIndex        =   16
         Top             =   390
         Width           =   690
      End
      Begin VB.Label lblDoc_NO 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่ พ.1-26"
         Height          =   195
         Left            =   1155
         TabIndex        =   15
         Top             =   780
         Width           =   870
      End
      Begin VB.Label lblUser 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ผู้ซื้อ"
         Height          =   195
         Left            =   1725
         TabIndex        =   14
         Top             =   1500
         Width           =   300
      End
      Begin VB.Label lblStartDate 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่ พ.1-26"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1200
         TabIndex        =   13
         Top             =   1133
         Width           =   825
      End
      Begin VB.Label lblEndDate 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึงวันที่"
         Height          =   195
         Left            =   5235
         TabIndex        =   12
         Top             =   1140
         Width           =   495
      End
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   60
      TabIndex        =   1
      Top             =   5820
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   8250
      TabIndex        =   0
      Top             =   5820
      Width           =   1335
   End
   Begin GridEX20.GridEX grdData 
      Height          =   3795
      Left            =   60
      TabIndex        =   2
      Top             =   1950
      Width           =   9525
      _ExtentX        =   16801
      _ExtentY        =   6694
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
      FormatStyle(1)  =   "frmACCS224_2s.frx":0000
      FormatStyle(2)  =   "frmACCS224_2s.frx":00E0
      FormatStyle(3)  =   "frmACCS224_2s.frx":023C
      FormatStyle(4)  =   "frmACCS224_2s.frx":02EC
      FormatStyle(5)  =   "frmACCS224_2s.frx":03A0
      FormatStyle(6)  =   "frmACCS224_2s.frx":0478
      FormatStyle(7)  =   "frmACCS224_2s.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmACCS224_2s.frx":0550
   End
End
Attribute VB_Name = "frmACCS224_2s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmACCS224_2s"
Private Const SCREEN_ID = "ACCS224_2s"
Private Const TITLE_NAME = "ข้อมูลใบบันทึกหลักฐานข้อตกลงซื้อสิ่งของจากการขายทอดตลาด"

Private Enum COL
   DOC_BUDGET_YEAR
   P126_DOC_DATE
   P126_DOC_NO
   DISPOSAL_DOC_NO
   BIDDER_NAME
   TOTAL_PRICE
   PAY_AMT
   REMAIN_AMT
   REF_DOC_ID
   E13_P126_FLAG
   count
End Enum

Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private mLock As ClsLockUI
Private bFromLoad As Boolean
Private mP126DocNo As String
Private mCancel As Boolean
Private mRevenueTypeId As String
Private mBudgetYear As String
Private mE13P126Flag As String

Public Property Let pBudgetYear(sVal As String)
   mBudgetYear = sVal
End Property

Public Property Get pBudgetYear() As String
   pBudgetYear = mBudgetYear
End Property

Public Property Get pP126DocNo() As String
   pP126DocNo = mP126DocNo
End Property

Public Property Get pE13P126Flag() As String
   pE13P126Flag = mE13P126Flag
End Property

Public Property Let pRevenueTypeId(sVal As String)
   mRevenueTypeId = sVal
End Property

Public Property Get pCancel() As Boolean
   pCancel = mCancel
End Property

'================================= Sub Program =================================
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

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบประมาณที่ประกาศขาย", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ พ.1-26", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ พ.1-26", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบประกาศ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้ซื้อ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาประมูล", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ชำระแล้ว", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "คงเหลือ", 4, jgexAlignRight)
 
   m_TotalWidth = 20
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   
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

Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClearField
   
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
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle
Dim ctrl As control
   
   For Each ctrl In Me.Controls
      Call ClearControlData(ctrl)
   Next ctrl
   
   Call ClearGrid
   Call SetDefaultControl
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   Dim errType As Enum_ErrorType
   
   If Not AccValidate_Lengh(txtBudgetYear.Text, Label1.Caption, 4, 4, True) Then
      mLock.UnlockUI
      txtBudgetYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If CInt(txtBudgetYear.Text) > CInt(mBudgetYear) Then
      MsgBox "ปีงบประมาณที่ประกาศขายต้องไม่มากกว่าปีงบประมาณที่ลงบัญชีออกใบเสร็จฯ", vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      txtBudgetYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtP126DocNo.Text, "เลขที่ พ.126", 1, 40) Then
      mLock.UnlockUI
      txtP126DocNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   
    If Not AccValidate_Lengh(txtDisposalDocNo.Text, "เลขที่ใบประกาศ", 1, 40) Then
      mLock.UnlockUI
      txtDisposalDocNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_FromTo(mskDate(0).Text, mskDate(1).Text, "วันที่ พ.1-26", "ถึงวันที่", , , , errType) Then
      mLock.UnlockUI
      If errType = ERR_TYPE_FROM Then
         mskDate(0).SetFocus
      Else
         mskDate(1).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtBidderName.Text, "ผู้ซื้อ", 1, 100) Then
      mLock.UnlockUI
      txtBidderName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not ValidateData Then GoTo BEFORE_EXIT
   cmdSelect.Enabled = A2_LstDisposalForRcp
   
   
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
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call SelectData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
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
   Call InitForm_Style(Me, True, True, True)
   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"


   Call CenterForm(Me)
   Call SetUi
   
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

Private Sub SetUi()
On Error GoTo ErrHandle
   
   Dim i As Integer
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   
   mCancel = True
   
   For i = 0 To cmdDate.count - 1
      cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
   Next

   Call initGrid
   i = 0
   
   Call SetSmartTextBoxProperty(txtOrgCode, i, True, , , Align_Center)
   Call SetSmartTextBoxProperty(txtOrgName, i, True)
   Call SetSmartTextBoxProperty(txtBudgetYear, i, True, eNumberOnly, 4, Align_Center)
   Call SetSmartTextBoxProperty(txtP126DocNo, i, , , 40)
   Call SetSmartTextBoxProperty(txtDisposalDocNo, i, , , 40)
   Call SetCtrlProperty(mskDate(0), i)
   Call SetCtrlProperty(cmdDate(0), i)
   Call SetCtrlProperty(mskDate(1), i)
   Call SetCtrlProperty(cmdDate(1), i)
   Call SetSmartTextBoxProperty(txtBidderName, i, , , 100)
   
   Call SetCtrlProperty(cmdSearch, i)
   Call SetCtrlProperty(cmdClear, i)
   Call SetCtrlProperty(grdData, i)
   Call SetCtrlProperty(cmdSelect, i)
   Call SetCtrlProperty(cmdExit, i)
   
   Call SetDefaultControl
   cmdSelect = False
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetUI")
   err.Raise gErrhandler.LastErrNo, "SetUI", gErrhandler.LastErrMsg
End Sub

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate(Index))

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

Private Sub grdData_DblClick()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call SelectData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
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

Private Sub txtP126DocNo_Change()
On Error GoTo ErrHandle
   
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtP126DocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SelectData()
On Error GoTo ErrHandle
   Dim row As Long
   
   row = grdData.row
   
   If row < 1 Or mCArray.ItemCount <= 0 Then GoTo BEFORE_EXIT
   mP126DocNo = mCArray(row, COL.P126_DOC_NO)
   mE13P126Flag = mCArray(row, COL.E13_P126_FLAG)
   mBudgetYear = txtBudgetYear.Text
   mCancel = False
   Me.Hide
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectData")
   err.Raise gErrhandler.LastErrNo, "SelectData", gErrhandler.LastErrMsg
End Sub

Private Function A2_LstDisposalForRcp() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim rowcount As Long
   Dim sData As String
   Dim i As Long
   Dim pCode As String
   Dim cls As clsPipeData
   Dim pData() As String
      
   A2_LstDisposalForRcp = False
   
   pSASD = gSaSc.SASDAlloc
   mCArray.Clear
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A2_LstDisposalForRcp", pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then
      mLock.UnlockUI
      If txtBudgetYear.Enabled Then txtBudgetYear.SetFocus
      GoTo BEFORE_EXIT
   End If

   rowcount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))
   Set cls = New clsPipeData

   Call cls.Init(gSaSc, ColumnPipe, rowcount, COL.count, rcode)
      
   Call cls.SetValue(COL.REF_DOC_ID, "REF_DOC_ID")
   Call cls.SetValue(COL.DOC_BUDGET_YEAR, "DOC_BUDGET_YEAR")
   Call cls.SetValue(COL.P126_DOC_DATE, "P126_DOC_DATE")
   Call cls.SetValue(COL.P126_DOC_NO, "P126_DOC_NO")
   Call cls.SetValue(COL.BIDDER_NAME, "BIDDER_NAME")
   Call cls.SetValue(COL.TOTAL_PRICE, "TOTAL_PRICE")
   Call cls.SetValue(COL.PAY_AMT, "PAY_AMT")
   Call cls.SetValue(COL.REMAIN_AMT, "REMAIN_AMT")
   Call cls.SetValue(COL.DISPOSAL_DOC_NO, "DISPOSAL_DOC_NO")
   Call cls.SetValue(COL.E13_P126_FLAG, "E13_P126_FLAG")
   
   For i = 0 To rowcount - 1
      ReDim pData(0 To COL.count) As String
      pData(COL.REF_DOC_ID) = cls.GetValue(COL.REF_DOC_ID)
      pData(COL.DOC_BUDGET_YEAR) = cls.GetValue(COL.DOC_BUDGET_YEAR)
      pData(COL.P126_DOC_DATE) = ThaiDate(cls.GetValue(COL.P126_DOC_DATE))
      pData(COL.P126_DOC_NO) = cls.GetValue(COL.P126_DOC_NO)
      pData(COL.DISPOSAL_DOC_NO) = cls.GetValue(COL.DISPOSAL_DOC_NO)
      pData(COL.BIDDER_NAME) = cls.GetValue(COL.BIDDER_NAME)
      pData(COL.E13_P126_FLAG) = cls.GetValue(COL.E13_P126_FLAG)
      pData(COL.TOTAL_PRICE) = Format_Money(cls.GetValue(COL.TOTAL_PRICE))
      pData(COL.PAY_AMT) = Format_Money(cls.GetValue(COL.PAY_AMT))
      pData(COL.REMAIN_AMT) = Format_Money(cls.GetValue(COL.REMAIN_AMT))
      mCArray.Add pData
   Next i
   
   
   A2_LstDisposalForRcp = True
   
BEFORE_EXIT:
   mCGridEx.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "A2_LstDisposalForRcp")
   err.Raise gErrhandler.LastErrNo, "A2_LstDisposalForRcp", gErrhandler.LastErrMsg
End Function

Private Function AddVar(pSASD As Long) As Boolean
On Error GoTo ErrHandle

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", txtBudgetYear.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REVENUE_TYPE_ID", mRevenueTypeId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "P126_DOC_NO", txtP126DocNo.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DISPOSAL_DOC_NO", txtDisposalDocNo.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BIDDER_NAME", txtBidderName.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "P126_DOC_DATE_FR", DateDMY2YMD(mskDate(0).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "P126_DOC_DATE_TO", DateDMY2YMD(mskDate(1).Text)) Then GoTo BEFORE_EXIT
   
   AddVar = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVar")
   err.Raise gErrhandler.LastErrNo, "AddVar", gErrhandler.LastErrMsg
End Function

Private Sub SetDefaultControl()
On Error GoTo ErrHandle
   
   txtOrgCode.Text = Format_Org(gUser.org_fullcode)
   txtOrgName.Text = gUser.org_name
   txtBudgetYear.Text = mBudgetYear
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetDefaultControl")
   err.Raise gErrhandler.LastErrNo, "SetDefaultControl", gErrhandler.LastErrMsg
End Sub
